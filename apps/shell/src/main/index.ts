import { WHITEBOARD_NAME } from '../../../whiteboard/src/shared/name'
import { execSync } from 'node:child_process'
import {
  cpSync,
  existsSync,
  mkdirSync,
  readFileSync,
  readdirSync,
  renameSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs'
import { randomUUID } from 'node:crypto'
import { basename, dirname, extname, join, resolve } from 'node:path'
import { mkdir, mkdtemp, rm, readFile, rename, stat, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import {
  BrowserWindow,
  Menu,
  app,
  clipboard,
  dialog,
  ipcMain,
  nativeImage,
  nativeTheme,
  screen,
  session,
  shell,
  webContents,
} from 'electron'
import type { MenuItemConstructorOptions, NativeImage, Rectangle, WebContents } from 'electron'
import { atomicCopyFile, atomicWriteFile } from './atomic-write'
import { openTrash } from './trash'
import { registerAiNamingIpc } from './ai-naming-service'
import { tabStripOverlay } from './title-bar-overlay'
import { shellWindowBackground } from './window-background'
import {
  applyUiScaleTo,
  applyUiScaleToAll,
  changeUiScale,
  onUiScaleChanged,
  readUiScale,
} from './ui-scale'
import menuDocxIcon1x from './assets/menu-docx.png?asset'
import menuDocxIcon2x from './assets/menu-docx@2x.png?asset'
import menuXlsxIcon1x from './assets/menu-xlsx.png?asset'
import menuXlsxIcon2x from './assets/menu-xlsx@2x.png?asset'
import menuPptxIcon1x from './assets/menu-pptx.png?asset'
import menuPptxIcon2x from './assets/menu-pptx@2x.png?asset'
import menuPdfIcon1x from './assets/menu-pdf.png?asset'
import menuPdfIcon2x from './assets/menu-pdf@2x.png?asset'
import menuMdIcon1x from './assets/menu-md.png?asset'
import menuMdIcon2x from './assets/menu-md@2x.png?asset'
import {
  configureWhiteboard,
  registerWhiteboardIpc,
  requestWhiteboardSave,
  whiteboardFileRenamed,
  discardWhiteboardRecovery,
  saveWhiteboardTo,
  whiteboardPage,
  legacyVisioMessage,
} from '../../../whiteboard/src/main/whiteboard-main'
import type { BoardPicture } from '../../../whiteboard/src/main/board-picture'
import { LEGACY_VISIO_RE, VISIO_EXTENSIONS } from '../../../whiteboard/src/shared/visio'
import { OPENABLE_EXTENSIONS, OPENABLE_FAMILIES } from '@genoffice/electron-utils/openable-files'
import { insertPictureInTab } from '../../../slides/src/main/external-picture'
import { insertIntoLatestTab, type InsertHost } from './whiteboard-insert'
import menuHtmlIcon1x from './assets/menu-html.png?asset'
import menuHtmlIcon2x from './assets/menu-html@2x.png?asset'
import menuHomeIcon1x from './assets/menu-home.png?asset'
import menuHomeIcon2x from './assets/menu-home@2x.png?asset'
import menuWhiteboardIcon1x from './assets/menu-whiteboard.png?asset'
import menuWhiteboardIcon2x from './assets/menu-whiteboard@2x.png?asset'
import { createI18n, htmlLang, isLang, normalizeLang, setUiLang, type Lang } from '@genoffice/i18n'
import {
  EXCLUDED_FOLDERS_KEY,
  isUnderExcludedFolder,
  normalizeExcludedFolders,
  readExcludedFolders,
  DEFAULT_SAVE_DIR_KEY,
  DROP_OPEN_CHANNEL,
  USER_FILE_PATHS_SEEN_CHANNEL,
  seenFilePaths,
  isBesideDocument,
  sharedPathGrants,
  GITHUB_REPO_URL,
  appMenuLabels,
  appMenuTemplate,
  contextMenuLabels,
  editMenuTemplate,
  installContextMenu,
  installNavigationGuard,
  isUsableSaveDir,
  HEADLESS_EXIT,
  formatHeadlessEnvelope,
  headlessExitCode,
  parseHeadlessExportArgv,
  isHiddenExportPath,
  setHeadlessMode,
  type HeadlessArgvParse,
  showOpenDialogWithMemory,
  showSaveDialogWithMemory,
  windowMenuTemplate,
  aboutMenuItem,
  checkUpdatesMenuItem,
  setSettingsInvoker,
  setUpdateCheckInvoker,
  settingsMenuItem,
  installRendererProtocol,
  AUTHOR_NAME_KEY,
  readAuthorNameSetting,
  sanitizeAuthorName,
  systemAuthorName,
  readLegacyImportPrompt,
  writeLegacyImportPrompt,
  readPdfDefaultZoom,
  sanitizePdfDefaultZoom,
  writePdfDefaultZoom,
  tileWindows,
} from '@genoffice/electron-utils'
import { createMainProcessProxyDispatcher } from '@genoffice/electron-utils/main-proxy'
import {
  readAppSettings,
  writeAppSetting,
  writeAppSettings,
  writeAppSettingThen,
} from './app-settings'
import { OPEN_DOCUMENTS_FILE, clearOpenDocuments, publishOpenDocuments } from './open-documents'
import {
  consumeLastSessionPlan,
  LAST_SESSION_DOCUMENTS_KEY,
  LAST_SESSION_RESTORE_IN_FLIGHT_KEY,
  LAST_SESSION_RESTORE_FAILURES_KEY,
  RESTORE_LAST_SESSION_KEY,
  restoreLastSessionEnabled,
  scheduleRestoreRelease,
  watchRestoreLoadSignals,
  type LastSessionConsumption,
  type RestoreRelease,
} from './last-session'
import { startControlServer, type ControlServer } from './control-server'
import { controlHandler, gotoTabTarget, parseOpenPage } from './control-handlers'
import { installCliLinkBestEffort } from './cli-link'
import { createDefaultAppService, execFileRunner } from './default-app'
import { registerIntegrationsIpc } from './integrations-ipc'
import { makeUserCliRunner, registerUserSkillsIpc } from './user-cli'
import {
  ANALYTICS_ENABLED_KEY,
  analyticsEnabledFrom,
  createAnalytics,
  ensureAnalyticsClientState,
  extractPackagedAnalyticsKeys,
  markAnalyticsFirstLaunchSent,
} from './analytics'
import type { Analytics, AnalyticsKeys } from './analytics'
import { resolveGskAppId } from './gsk-app-id'
import { setGskAppId } from '@genoffice/ai-provider'
import {
  LAST_RUN_VERSION_KEY,
  STAR_PROMPT_KEY,
  asStarPromptState,
  isUpgradeLaunch,
  shouldShowStarPrompt,
  shouldShowUpgradeStarPrompt,
  withDocOpen,
  withFirstRun,
  withResolved,
  withShown,
} from './star-prompt'
import {
  clearCloudProjectsStore,
  cloudProjectExternalUrl,
  readCloudProjectsStore,
  syncCloudProjects,
} from './cloud-projects'
import { handleDroppedFiles, unsupportedDropMessage } from './dropped-files'
import { collectLaunchPaths } from './launch-paths'
import { MAX_GENERATED_IMAGE_BYTES } from '@genoffice/electron-utils/generated-images'
import { fetchRemoteImage, readBodyCapped } from '@genoffice/electron-utils/remote-image'
import {
  generateImageTool,
  genofficeLogout,
  gskLoginInfo,
  loadGenofficeAuth,
  setGenofficeLoginSuccessListener,
  setGskProxyUrl,
  startGenofficeLogin,
  watchGskApiKey,
} from '@genoffice/ai-search'

import {
  buildDocsMenu,
  configureDocsRuntime,
  docsFileRenamed,
  readRecentFiles,
  readStarredFiles,
  readStarredGroupMap,
  readStarredGroups,
  recordRecentFile,
  removeRecentFiles,
  removeStarredFiles,
  addStarredFiles,
  replaceRecentFile,
  registerAiIpc,
  registerProjectIpc,
  setStarredGroup,
  toggleStarredFile,
  registerDocsIpc,
  exportDocsHeadless,
  setDocsExtraFileMenuItems,
  setDocsMenuDecorator,
  setDocsMenuGate,
  setDocsShellHooks,
  createAiDocument,
  projectFilePaths,
  projectFileRenamed,
  setDocsHostWindowHook,
  setDocsShellWindow,
  setDocsFileSavedHook,
  setDocsFileOpenedHook,
  setSessionPathResolver,
  defaultSaveDir,
  uniquePathIn,
  authorizeMcpDocWrite,
  docsQueryCloseState,
} from '../../../docs/src/main/docs-main'
import { ProjectStore } from '@genoffice/project-store'
import {
  buildConversationExport,
  buildConversationsZip,
  safeExportBase,
  timestampStamp,
} from './kb-export'
import { blankXlsxBuffer } from '@genoffice/xlsx-gateway/gateway/csv-import-xlsx'
import {
  renameVersionBranch,
  listVersions,
  readVersion,
  status as versionStatus,
  commitVersion,
  onVersionsCommitted,
  isExternalMirrorEnabled,
  setExternalMirrorEnabled,
  ensureRepo,
  versionExistsInHistory,
  deleteVersion,
  exportHistory,
  findExternalGitRepo,
  listExternalRemotes,
  listMirrorBranches,
  syncMirrorBranches,
  getRemoteUrlFor,
  queueVersionCommitMessage,
  clearQueuedVersionCommitMessage,
  documentsHaveSameContent,
} from '@genoffice/doc-versioning'
import { diffTexts, extractText, formatFromPath } from '@genoffice/doc-diff'
import { blankPdfBuffer } from '../../../pdf/src/main/blank-pdf'
import {
  applyMcpSettings,
  buildInProcessTools,
  clearMcpLogs,
  configureMcpRuntime,
  getMcpRecentLogs,
  mcpLogFilePath,
  mcpStatus,
  revealMcpLogFile,
  startMcpFromSettings,
  stopMcpSync,
  type McpSettings,
} from './mcp/app-mcp'
import { createCliRunner } from './mcp/cli-runner'
import { installVoiceControl } from './voice/voice-control'
import { DEFAULT_MCP_PORT } from './mcp/mcp-server'
import { createDocsControl, installDocsBridge } from './mcp/docs-bridge'
import { createSlidesControl } from './mcp/slides-bridge'
import { createSheetsControl, installSheetsBridge } from './mcp/sheets-bridge'
import {
  createOpenDocumentsControl,
  createOpenTargetResolver,
  type OpenTargetDeps,
} from './mcp/open-documents-bridge'
import { createWhiteboardControl, createWhiteboardTargetResolver } from './mcp/whiteboard-bridge'
import { boardReadout } from './mcp/tools/whiteboard-tools'
import {
  configureSheetsRuntime,
  exportSheetsPdfHeadless,
  hasActiveQueuedWorkbook,
  installSheetsMenu,
  markSheetsShuttingDown,
  resolveSheetsSessionPath,
  discardSheetsRecovery,
  markSheetsUnsavedNew,
  markSheetsUntitledPath,
  pendingUnsavedNewRecoveries,
  unmarkSheetsUnsavedNew,
  sheetsSuggestedPathTaken,
  authorizeMcpSheetWrite,
  sendSheetsMenuAction,
  sheetsFileRenamed,
  setSheetsActivateTabHook,
  setSheetsCloseTabHook,
  setSheetsExtraFileMenuItems,
  setSheetsHostWindowHook,
  setSheetsShellWindow,
  setSheetsWorkbookOpenedHook,
  startSheetsCaptureServer,
  stopSheetsSidecar,
} from '../../../sheets/src/main/sheets-main'
import { setDelimitedImportLimit } from '../../../sheets/src/main/csv-import-limit'
import {
  configureSlidesRuntime,
  discardSlidesRecovery,
  exportSlidesPdfHeadless,
  installSlidesMenu,
  readSlidesRecentFiles,
  replaceSlidesRecentFile,
  setSlidesCloseTabHook,
  setSlidesNewDeckHook,
  setSlidesExtraFileMenuItems,
  setSlidesOpenedHook,
  setSlidesFileMovedHook,
  setSlidesHostWindowHook,
  setSlidesShellWindow,
  setSlidesShowBleed,
  slidesFileRenamed,
} from '../../../slides/src/main/slides-main'
import {
  configurePdfRuntime,
  flushPdfSave,
  markPdfUntitledPath,
  pdfCarriesOldVersions,
  pdfFileRenamed,
  pdfIsDirty,
  requestPdfSaveAs,
  sendPdfPrintRequest,
  setPdfRenamedHook,
  setPdfRedactionSavedHook,
  setPdfSaveAsInFlight,
} from '../../../pdf/src/main/pdf-main'
import { PDF_CHANNELS } from '../../../pdf/src/shared/ipc'
import { convertPdfFileToDocxLocalWithPrompt, ensurePdfium, PdfLoadError } from './pdf2docx-local'
import { convertPdfFileToPptxLocalWithPrompt } from './pdf2pptx-local'
import { renderObjectPreview, type ObjectPreviewDeps } from './object-preview'
import { extract as pdfExtract } from '../../../../packages/pdf2docx/src'
import { convertPdfFileToXlsxLocalWithPrompt } from './pdf2xlsx-local'
import { closePdfPasswordDialog, promptPdfPassword } from './pdf-password-dialog'
import {
  configureMarkdownRuntime,
  exportMarkdownPdfHeadless,
  markdownDiscardPendingAssets,
  markdownFileRenamed,
  markdownReadText,
  markdownSaveToPath,
  requestMarkdownSave,
  sendMarkdownExportRequest,
  sendMarkdownNameWithAiRequest,
  sendMarkdownPrintRequest,
  setMarkdownDocxExportedHook,
  setMarkdownFileSavedHook,
} from '../../../markdown/src/main/markdown-main'
import {
  configureHtmlRuntime,
  exportHtmlHeadless,
  htmlDiscardPendingAssets,
  htmlFileRenamed,
  htmlReadText,
  htmlSaveToPath,
  registerPrivilegedSchemes,
  requestHtmlSave,
  sendHtmlExportRequest,
  sendHtmlNameWithAiRequest,
  sendHtmlPrintRequest,
  setHtmlDocxExportPrepareHook,
  setHtmlDocxExportedHook,
  setHtmlFileSavedHook,
  setHtmlPresentHooks,
  setHtmlProvisionalTitleHook,
} from '../../../html/src/main/html-main'
import type {
  AccountLoginEvent,
  AutoSaveDefault,
  AuthorNameSetting,
  FolderListing,
  FolderRoot,
  MoveConflictPolicy,
  MoveResult,
  NewFileOpts,
  RecentEntry,
  RecentPage,
  RenameResult,
  DocTheme,
  StarPromptShow,
  UiTheme,
  FileSearchPage,
  FileSearchQuery,
  FileSearchRerank,
  FileSearchSettings,
} from '../shared/home-api'
import { CSV_IMPORT_LIMIT_CHOICES_MB, HOME_CHANNELS } from '../shared/home-api'
import { csvImportLimitMb } from './csv-import-limit'
import {
  normalizeAiPanelPrefs,
  sameAiPanelPrefs,
  type AiPanelPrefs,
} from '@genoffice/ui/ai-panel-prefs'
import {
  MEASUREMENT_UNIT_CHANNELS,
  defaultMeasurementUnit,
  isMeasurementUnit,
  type MeasurementUnitState,
} from '@genoffice/ui/measurement'
import type { TabKind } from '../shared/tabs-api'
import { TABS_CHANNELS } from '../shared/tabs-api'
import {
  VERSIONS_CHANNELS,
  type VersionsDrawerState,
  type VersionsBufferInfo,
  type VersionsCommitResult,
} from '../shared/versions-api'
import { parseHoverCardRequest } from '../shared/tab-hover-card'
import { tabFolderLabels } from '../shared/tab-names'
import { tabStripHeight } from '../shared/tab-drag-geometry'
import { showErrorDialog } from './error-dialog'
import { startRendererWatchdog } from './renderer-watchdog'
import { handleRendererGone, isUnexpectedGone } from './renderer-gone'
import { createTaskLimitProbe, TASK_LIMIT_SAMPLE_MS } from './task-limit'
import {
  capStatPaths,
  matchesExtFamily,
  normalizeRecentQuery,
  pageRecentPaths,
  statPathEntriesAsync,
} from './recent-files'
import { isMoveSource, isUserVisibleFile, type FileTargetSources } from './file-targets'
import {
  DOCX_RE,
  HTML_RE,
  WHITEBOARD_RE,
  PDF_RE,
  PPTX_RE,
  TEXT_RE,
  XLSX_RE,
  renameStaysInApp,
} from './app-routing'
import { isSameFile, pdfSaveAsTarget, isValidRawRenameName } from './rename-validation'
import {
  FolderWatcher,
  createFolder,
  describeRoot,
  isInsideRoot,
  pathsUnder,
  listFolder,
  movePathsInto,
  rebasePath,
  renameFolder,
  uniqueNameIn,
  type FolderErrors,
} from './folder-tree'
import {
  FOLDER_ROOTS_KEY,
  describeExtraRoot,
  readExtraRoots,
  withExtraRoot,
  withoutExtraRoot,
} from './folder-roots'
import extractWorkerPath from './file-index/extract-worker?modulePath'
import { FileIndexer } from './file-index/indexer'
import { FileIndexStore } from './file-index/store'
import { normalizeFileSearchSettings, probeDecision, SearchReranker } from './file-index/rerank'
import {
  createKnowledgeDocument,
  listKnowledgeFiles,
  parseKbCreateRequest,
  readKnowledgeFilePage,
  searchKnowledgeBase,
} from './knowledge-base'
import { createFileViaCli } from './mcp/headless-cli'
import { homeCliContext, runHomeCli, type HomeCliDeps } from './home-cli'
import { sanitizeFileBase } from './mcp/tools/document-tools'
import { runHeadlessExport, type HeadlessExporters } from './headless-export'
import { tabKeyAction } from './tab-keys'
import { createTabHoverCard, type TabHoverCard } from './tab-hover-card'
import { parseCollapsedIds, tabListGroups, type TabListEntry } from './tab-list-menu'
import { TabManager } from './tab-manager'
import { tabMenuTemplate, type TabMenuActions, isProgramFile } from './tab-menu'
import { runTabDocumentAction, type TabDocumentAction } from './tab-document-actions'
import { duplicateDocumentFile } from './tab-duplicate'
import { closeTabsInOrder, createRecentlyClosedTracker } from './tab-lifecycle'
import {
  installShellWindowBoundsPersistence,
  readShellWindowState,
  SHELL_WINDOW_DEFAULT_HEIGHT,
  SHELL_WINDOW_DEFAULT_WIDTH,
  SHELL_WINDOW_MIN_HEIGHT,
  SHELL_WINDOW_MIN_WIDTH,
} from './window-bounds'
import { installShellCloseGuard } from './window-close-guard'
import {
  activateDetached,
  closeDetachedForWebContents,
  closeDetachedWithoutPrompt,
  describeDetachedWebContents,
  createDetachedEditorWindow,
  detachedFileForWebContents,
  detachedFilePaths,
  detachedOpenDocuments,
  detachedRenameFile,
  detachedSetFileFor,
  detachedWebContentsFor,
  detachedSetTitleFor,
  detachedWindowForWebContents,
  detachedTabsOf,
  detachedWindowsOf,
  holdDocking,
  dockBandFor,
  releaseDetachedOf,
  dragTornWindow,
  endTornDrag,
  findDetachedTabByPath,
  focusDetachedByPath,
  focusedDetachedKind,
  focusedDetachedTab,
  isDetachedEditorWindow,
  isDetachedTabId,
  isTearingOff,
  setDetachedChangedListener,
  setDockHost,
  takeTornTab,
} from './detached-windows'
import { applyUpdateChannel, checkForUpdatesNow, initAutoUpdater } from './updater'
import { holdUpdateWindow } from './update-window'
import { isUpdateChannel, type UpdateChannel } from '../shared/update-api'

/**
 * GenOffice unified shell: ONE Electron app, ONE BrowserWindow, hosting the
 * docs and sheets modules as WebContentsView tabs behind a WPS-style tab
 * strip. The shell owns the lifecycle — single-instance lock, file-
 * association routing by extension, and per-active-tab menu switching.
 * Renderers load from each module's build output (apps/docs/out,
 * apps/sheets/out), so build those before running the shell.
 */

// When the launcher (the CLI's export spawn, a terminal, a script) has gone away,
// the inherited stdio pipes are closed and the next console.* or Node warning
// write fails with EPIPE. Node's console drops its error listener before the
// async failure fires, so without a persistent one Electron shows an
// "Uncaught Exception: write EPIPE" dialog on quit.
for (const stream of [process.stdout, process.stderr]) {
  stream?.on('error', (err: NodeJS.ErrnoException) => {
    if (err.code !== 'EPIPE') throw err
  })
}

// ANY unpacked run (`npm run shell`, `npm run dev`, `npx electron .`) must not
// share the installed app's userData or single-instance lock — otherwise a dev
// run silently quits and forwards its argv to the running installed GenOffice.
// GENOFFICE_USER_DATA: test drivers point this at a scratch dir so an
// automated instance can run alongside the dev instance (separate lock).
if (!app.isPackaged) {
  // A development build is a differently signed binary that carries the same
  // application name as the installed app, so both would share one "Safe
  // Storage" keychain item: macOS would then ask the user for the keychain
  // password, and a dev run could leave the installed app prompting for its
  // own key. Dev and test profiles therefore use Chromium's mock keychain and
  // never touch the real one. Set here, before anything can use safeStorage.
  // What such a run encrypts, the installed app cannot decrypt, and the other
  // way round: a secret kept with safeStorage must have a file of its own for
  // unpackaged runs (Markdown's image host: DEV_IMAGE_HOST_FILE), because
  // GENOFFICE_USER_DATA below can be any folder, the installed profile included.
  if (process.platform === 'darwin') app.commandLine.appendSwitch('use-mock-keychain')
  if (process.env.GENOFFICE_USER_DATA) {
    app.setPath('userData', process.env.GENOFFICE_USER_DATA)
  } else {
    // The dev profile used to live in "GenOffice Dev"; the space breaks
    // unquoted shell expansions, rsync targets and .desktop Exec= lines, and
    // XDG config entries are single tokens (genoffice#1817). "GenOffice-Dev" keeps the
    // family naming of the packaged profile ("GenOffice"). The old directory
    // moves once — it sits on the same volume as appData, so the rename is
    // atomic, and a concurrent dev instance keeps its open file handles.
    const appData = app.getPath('appData')
    const devDir = join(appData, 'GenOffice-Dev')
    const oldDevDir = join(appData, 'GenOffice Dev')
    let userData = devDir
    if (existsSync(oldDevDir) && !existsSync(devDir)) {
      try {
        renameSync(oldDevDir, devDir)
      } catch {
        // another dev instance holds the directory: keep using the old one so
        // the profile is not lost and the move is retried on the next launch
        userData = oldDevDir
      }
    }
    app.setPath('userData', userData)
  }
}

/**
 * `--headless-export <file> --to <format> --out <path> [--json]`: one document, no
 * window, one stdout line, then exit. Parsed at module scope so the dock icon
 * is gone before the app can bounce it and so every editor module sees the
 * headless flag before it registers anything.
 */
const headlessArgv = parseHeadlessExportArgv(process.argv)
if (headlessArgv.kind !== 'none') {
  setHeadlessMode(true)
  app.dock?.hide()
}

// The product rename from "AI Office" to GenOffice changed the userData path; migrate old user data once
if (app.isPackaged) {
  const oldDir = join(app.getPath('appData'), 'AI Office')
  const newDir = app.getPath('userData')
  const newEmpty = !existsSync(newDir) || readdirSync(newDir).length === 0
  if (newEmpty && existsSync(oldDir)) cpSync(oldDir, newDir, { recursive: true })
}

// module build outputs: packaged builds carry them as extraResources
// (resources/modules/*, resources/native/*); dev/unpacked resolves them
// relative to apps/shell in the monorepo layout.
const SIDECAR_EXE = process.platform === 'win32' ? 'xlsx-sidecar.exe' : 'xlsx-sidecar'
const APPS_ROOT = join(app.getAppPath(), '..')
const DOCS_OUT = app.isPackaged
  ? join(process.resourcesPath, 'modules', 'docs')
  : join(APPS_ROOT, 'docs', 'out')
const SHEETS_OUT = app.isPackaged
  ? join(process.resourcesPath, 'modules', 'sheets')
  : join(APPS_ROOT, 'sheets', 'out')
const SLIDES_OUT = app.isPackaged
  ? join(process.resourcesPath, 'modules', 'slides')
  : join(APPS_ROOT, 'slides', 'out')
const PDF_OUT = app.isPackaged
  ? join(process.resourcesPath, 'modules', 'pdf')
  : join(APPS_ROOT, 'pdf', 'out')
let cliRunner: ReturnType<typeof createCliRunner> | null = null
/** the bundled genoffice CLI on the app's own Node runtime (MCP headless tools, Ask AI create_document) */
function bundledCliRunner(): ReturnType<typeof createCliRunner> {
  cliRunner ??= createCliRunner({
    executable: process.execPath,
    entry: app.isPackaged
      ? join(process.resourcesPath, 'cli', 'genoffice.cjs')
      : join(APPS_ROOT, '..', 'packages', 'cli', 'dist', 'genoffice.cjs'),
    // the sheets engine the app itself runs; the CLI's own lookup only knows the packaged layout and a checkout
    env: existsSync(SIDECAR_BIN) ? { XLSX_SIDECAR_PATH: SIDECAR_BIN } : {},
  })
  return cliRunner
}

const MARKDOWN_OUT = app.isPackaged
  ? join(process.resourcesPath, 'modules', 'markdown')
  : join(APPS_ROOT, 'markdown', 'out')
const WHITEBOARD_OUT = app.isPackaged
  ? join(process.resourcesPath, 'modules', 'whiteboard')
  : join(APPS_ROOT, 'whiteboard', 'out')
const HTML_OUT = app.isPackaged
  ? join(process.resourcesPath, 'modules', 'html')
  : join(APPS_ROOT, 'html', 'out')
const SIDECAR_BIN = app.isPackaged
  ? join(process.resourcesPath, 'native', SIDECAR_EXE)
  : join(APPS_ROOT, 'sheets', 'native', 'xlsx-engine', 'target', 'release', SIDECAR_EXE)

configureDocsRuntime({
  preloadPath: join(DOCS_OUT, 'preload', 'index.js'),
  rendererUrl: process.env.DOCS_RENDERER_URL,
  rendererFile: join(DOCS_OUT, 'renderer', 'index.html'),
})
configureSheetsRuntime({
  preloadPath: join(SHEETS_OUT, 'preload', 'index.js'),
  rendererUrl: process.env.SHEETS_RENDERER_URL,
  rendererFile: join(SHEETS_OUT, 'renderer', 'index.html'),
  sidecarPath: SIDECAR_BIN,
  openGeneratedPath: (path) => openGeneratedDocument(path),
  // The sheets AI's create_document (docx/pdf/md) funnels into the docs-owned
  // creation flow, like the pdf app below.
  createDocument: createAiDocument,
})
const OBJECT_PREVIEW_TIMEOUT_MS = 45_000
const objectPreviewDeps: ObjectPreviewDeps = {
  exportPdf: (module, input, outPath) =>
    module === 'docs'
      ? exportDocsHeadless(input, outPath, 'pdf', OBJECT_PREVIEW_TIMEOUT_MS)
      : module === 'sheets'
        ? exportSheetsPdfHeadless(input, outPath, OBJECT_PREVIEW_TIMEOUT_MS)
        : exportSlidesPdfHeadless(input, outPath, OBJECT_PREVIEW_TIMEOUT_MS),
  firstPage: async (pdf, scale) => {
    const pdfium = await ensurePdfium()
    const drawn = pdfExtract.withPdfDocument(pdfium, pdf, (doc) => {
      const page = pdfium._FPDF_LoadPage(doc, 0)
      if (!page) return null
      try {
        return pdfExtract.renderPagePng(pdfium, page, scale)
      } finally {
        pdfium._FPDF_ClosePage(page)
      }
    })
    if (!drawn) return null
    const image = nativeImage.createFromBuffer(Buffer.from(drawn.data))
    return { pixels: image.toBitmap(), ...image.getSize() }
  },
  toPng: (page, rect) =>
    nativeImage
      .createFromBitmap(Buffer.from(page.pixels), { width: page.width, height: page.height })
      .crop(rect)
      .toPNG(),
}
configureSlidesRuntime({
  preloadPath: join(SLIDES_OUT, 'preload', 'index.js'),
  rendererDevUrl: process.env.SLIDES_RENDERER_URL,
  rendererFilePath: join(SLIDES_OUT, 'renderer', 'index.html'),
  openGeneratedPath: (path) => openGeneratedDocument(path),
  renderObjectPreview: (bytes, ext) => renderObjectPreview(bytes, ext, objectPreviewDeps),
  createDocument: createAiDocument,
})
configurePdfRuntime({
  preloadPath: join(PDF_OUT, 'preload', 'index.js'),
  rendererUrl: process.env.PDF_RENDERER_URL,
  rendererFile: join(PDF_OUT, 'renderer', 'index.html'),
  openGeneratedPath: (path) => openGeneratedDocument(path),
  createDocument: createAiDocument,
})
configureMarkdownRuntime({
  preloadPath: join(MARKDOWN_OUT, 'preload', 'index.js'),
  rendererUrl: process.env.MARKDOWN_RENDERER_URL,
  rendererFile: join(MARKDOWN_OUT, 'renderer', 'index.html'),
  openGeneratedPath: (path) => openGeneratedDocument(path),
})
configureHtmlRuntime({
  preloadPath: join(HTML_OUT, 'preload', 'index.js'),
  rendererUrl: process.env.HTML_RENDERER_URL,
  rendererFile: join(HTML_OUT, 'renderer', 'index.html'),
  openGeneratedPath: (path) => openGeneratedDocument(path),
})
// privileged-scheme registration is only legal before app ready
registerPrivilegedSchemes()

// ---- UI language ----
// Persisted in userData/app-settings.json so the editor modules can read the
// same file when they pick up i18n later. GENOFFICE_LANG overrides for tests.

const APP_SETTINGS_PATH = () => join(app.getPath('userData'), 'app-settings.json')
const OPEN_DOCUMENTS_PATH = () => join(app.getPath('userData'), OPEN_DOCUMENTS_FILE)
/** only the instance holding the single-instance lock may write or remove the registry */
let ownsOpenDocumentsRegistry = false
let stopAuthWatch: (() => void) | null = null
const publishOpenDocumentsIfOwner = (paths: readonly string[]) => {
  if (ownsOpenDocumentsRegistry) publishOpenDocuments(OPEN_DOCUMENTS_PATH(), paths)
}

/** every open file: the shell's tabs plus the detached editor windows */
function publishAllOpenDocuments(): void {
  publishOpenDocumentsIfOwner([...(tabManager?.openFilePaths() ?? []), ...detachedFilePaths()])
}
setDetachedChangedListener(() => {
  publishAllOpenDocuments()
  // Docs greys Merge All Windows while no window of its own stands outside the strip
  const count = detachedWindowsOf('docs').length
  for (const wc of webContents.getAllWebContents())
    if (!wc.isDestroyed()) wc.send('win:detached-changed', count)
})

let uiLang: Lang | null = null

function currentLang(): Lang {
  if (uiLang) return uiLang
  if (process.env.GENOFFICE_LANG) {
    uiLang = normalizeLang(process.env.GENOFFICE_LANG)
    setUiLang(uiLang)
    return uiLang
  }
  const saved = readAppSettings(APP_SETTINGS_PATH()).language
  if (isLang(saved)) uiLang = saved
  uiLang ??= normalizeLang(app.getLocale())
  setUiLang(uiLang)
  return uiLang
}

function persistLang(lang: Lang): void {
  // write first: app-settings.json can be unwritable, and a language committed to
  // memory before the write survives only until the next launch
  writeAppSettingThen(APP_SETTINGS_PATH(), 'language', lang, (persisted) => {
    uiLang = persisted
    setUiLang(persisted)
  })
}

let cachedUpdateChannel: UpdateChannel | null = null

function currentUpdateChannel(): UpdateChannel {
  if (cachedUpdateChannel) return cachedUpdateChannel
  const saved = readAppSettings(APP_SETTINGS_PATH()).updateChannel
  cachedUpdateChannel = isUpdateChannel(saved) ? saved : 'stable'
  return cachedUpdateChannel
}

let cachedAutoUpdateCheck: boolean | null = null

function autoUpdateCheckEnabled(): boolean {
  cachedAutoUpdateCheck ??= readAppSettings(APP_SETTINGS_PATH()).autoUpdateCheck !== false
  return cachedAutoUpdateCheck
}

let cachedSilentInstallUpdate: boolean | null = null

function silentInstallUpdateEnabled(): boolean {
  cachedSilentInstallUpdate ??= readAppSettings(APP_SETTINGS_PATH()).silentInstallUpdate === true
  return cachedSilentInstallUpdate
}

let cachedTheme: UiTheme | null = null

function currentTheme(): UiTheme {
  if (cachedTheme) return cachedTheme
  const saved = readAppSettings(APP_SETTINGS_PATH()).theme
  cachedTheme = saved === 'light' || saved === 'dark' ? saved : 'system'
  return cachedTheme
}

let cachedDocTheme: DocTheme | null = null

function currentDocTheme(): DocTheme {
  if (cachedDocTheme) return cachedDocTheme
  const saved = readAppSettings(APP_SETTINGS_PATH()).documentTheme
  cachedDocTheme = saved === 'light' || saved === 'dark' ? saved : 'follow'
  return cachedDocTheme
}

/**
 * The ceiling a delimited import (a .csv/.tsv opened as a workbook) may reach,
 * in MB. The editors take it through setDelimitedImportLimit, so the value the
 * user picks applies to the next file they open.
 */
function currentCsvImportLimitMb(): number {
  return csvImportLimitMb(readAppSettings(APP_SETTINGS_PATH()))
}

let cachedAutoSaveDefault: AutoSaveDefault | null = null

function currentAutoSaveDefault(): AutoSaveDefault {
  if (cachedAutoSaveDefault) return cachedAutoSaveDefault
  const saved = readAppSettings(APP_SETTINGS_PATH())
  const updatedAt = saved.autoSaveDefaultUpdatedAt
  cachedAutoSaveDefault = {
    on: saved.autoSaveDefault === true,
    updatedAt: typeof updatedAt === 'number' && updatedAt > 0 ? updatedAt : 0,
  }
  return cachedAutoSaveDefault
}

/** MCP server settings (persisted in userData/app-settings.json; default off). */
function currentMcpSettings(): McpSettings {
  const saved = readAppSettings(APP_SETTINGS_PATH())
  const port = saved.mcpPort
  return {
    enabled: saved.mcpEnabled === true,
    port:
      typeof port === 'number' && Number.isInteger(port) && port > 0 && port < 65536
        ? port
        : DEFAULT_MCP_PORT,
    background: saved.mcpBackground === true,
    logging: saved.mcpLogging === true,
  }
}

let cachedTabSleepEnabled: boolean | null = null

/** "Stay on Home when opening a document" (genoffice#2990); off unless turned on */
let cachedStayOnHome: boolean | null = null
function stayOnHomeEnabled(): boolean {
  cachedStayOnHome ??= readAppSettings(APP_SETTINGS_PATH()).stayOnHomeWhenOpening === true
  return cachedStayOnHome
}

function tabSleepEnabled(): boolean {
  cachedTabSleepEnabled ??= readAppSettings(APP_SETTINGS_PATH()).tabSleepEnabled !== false
  return cachedTabSleepEnabled
}

let cachedAiPanelPrefs: AiPanelPrefs | null = null
function currentAiPanelPrefs(): AiPanelPrefs {
  if (cachedAiPanelPrefs) return cachedAiPanelPrefs
  const saved = readAppSettings(APP_SETTINGS_PATH())
  cachedAiPanelPrefs = normalizeAiPanelPrefs({
    side: saved.aiPanelSide,
    fontSize: saved.aiPanelFontSize,
    customFontSize: saved.aiPanelCustomFontSize,
    spellcheck: saved.aiPanelSpellcheck,
    openInNewDocs: saved.aiPanelOpenInNewDocs,
    showAiSidebar: saved.aiPanelShowSidebar,
    showAiAskTrigger: saved.aiPanelShowAskTrigger,
    replyStyle: saved.aiPanelReplyStyle,
  })
  return cachedAiPanelPrefs
}

// ---- anonymous usage analytics (see src/main/analytics.ts) ----
// Stays a no-op until initAnalytics() runs at startup; keyless builds
// (source/forks) keep the no-op forever, so every track() call is safe.

let analytics: Analytics = { active: false, track: () => {} }

let cachedAnalyticsEnabled: boolean | null = null

function analyticsEnabled(): boolean {
  cachedAnalyticsEnabled ??= analyticsEnabledFrom(readAppSettings(APP_SETTINGS_PATH()))
  return cachedAnalyticsEnabled
}

function resolveAnalyticsKeys(): AnalyticsKeys | null {
  // Only packaged extraMetadata is authoritative. Source/dev runs never read
  // runtime credentials and therefore remain a strict no-op.
  if (!app.isPackaged) return null
  try {
    return extractPackagedAnalyticsKeys(
      JSON.parse(readFileSync(join(app.getAppPath(), 'package.json'), 'utf8')),
      app.isPackaged,
    )
  } catch {
    return null
  }
}

function persistAnalyticsPreference(enabled: boolean): boolean {
  const previous = cachedAnalyticsEnabled
  // Change the in-memory gate before touching disk. The synchronous atomic
  // write prevents another event from being handled in between.
  cachedAnalyticsEnabled = enabled
  try {
    writeAppSettings(APP_SETTINGS_PATH(), { [ANALYTICS_ENABLED_KEY]: enabled })
    return true
  } catch (error) {
    cachedAnalyticsEnabled = previous
    throw error
  }
}

function initAnalytics(): void {
  try {
    let clientState: ReturnType<typeof ensureAnalyticsClientState> | null = null
    const getClientState = () => (clientState ??= ensureAnalyticsClientState(APP_SETTINGS_PATH()))
    analytics = createAnalytics({
      keys: resolveAnalyticsKeys(),
      getClientId: () => getClientState().clientId,
      isEnabled: analyticsEnabled,
      shouldTrackFirstLaunch: () => getClientState().firstLaunchPending,
      onFirstLaunchSent: () => markAnalyticsFirstLaunchSent(APP_SETTINGS_PATH()),
      // Country-only approximation from OS regional settings. This avoids an
      // IP lookup while populating GA4's built-in Country dimension.
      getCountryCode: () => app.getLocaleCountryCode(),
      // evaluated per event: ui_lang follows live language switches
      baseParams: () => ({
        app_version: app.getVersion(),
        platform: process.platform,
        os_version: process.getSystemVersion(),
        ui_lang: currentLang(),
      }),
    })
  } catch {
    // analytics must never block startup
  }
}

function voiceControlEnabled(): boolean {
  return readAppSettings(APP_SETTINGS_PATH()).voiceControlEnabled === true
}

// ---- first-run onboarding ----
// The GenTeam community page opened from the onboarding's second slide.
// Stable short link served by the genoffice.ai site; it 302s to the tokened
// invite link, which stays out of this repo and rotates server-side.
const GENTEAM_URL = 'https://genoffice.ai/join'

// Genspark credit-usage page opened from the account menu's credits row.
// Kept main-side so the renderer never supplies the URL.
const CREDIT_USAGE_URL = 'https://www.genspark.ai/credit-usage'

// ---- "star us on GitHub" prompt (see star-prompt.ts for the rules) ----

const readStarPrompt = () =>
  asStarPromptState(readAppSettings(APP_SETTINGS_PATH())[STAR_PROMPT_KEY])
const writeStarPrompt = (state: ReturnType<typeof readStarPrompt>) =>
  writeAppSetting(APP_SETTINGS_PATH(), STAR_PROMPT_KEY, state)

/** set at startup when this is the first launch after an upgrade; consumed by
 * the first starPromptShouldShow query of the session */
let upgradeStarPromptPending = false

/** a granted show, cached for the session: repeated queries (React StrictMode
 * double-effects, AppFrame remounts) must return the same answer instead of
 * burning another lifetime show or flipping to a snoozed "false" */
let starPromptSessionGrant: StarPromptShow | null = null

/** every successful document open counts toward the prompt's value threshold */
function recordStarPromptDocOpen(): void {
  try {
    const state = readStarPrompt()
    const next = withDocOpen(state)
    if (next !== state) writeStarPrompt(next)
  } catch {
    // settings write failures must never break opening a document
  }
}

// Stargazer count for the settings About pane; fetched main-side (the
// renderer CSP has no api.github.com) and cached per session — the exact
// number is decoration, staleness is fine.
let cachedGithubStars: number | null = null

async function fetchGithubStars(): Promise<number | null> {
  if (cachedGithubStars !== null) return cachedGithubStars
  try {
    const response = await fetch('https://api.github.com/repos/genspark-ai/genoffice', {
      headers: { Accept: 'application/vnd.github+json' },
      signal: AbortSignal.timeout(5000),
    })
    if (!response.ok) return null
    const body: unknown = await response.json()
    const count = (body as { stargazers_count?: unknown }).stargazers_count
    if (typeof count !== 'number' || !Number.isFinite(count)) return null
    cachedGithubStars = count
    return count
  } catch {
    return null
  }
}

const tMain = createI18n({
  zh: {
    menuTabSave: '保存',
    menuTabVersions: '历史版本',
    menuTabSaveAs: '另存为…',
    menuTabPrint: '打印…',
    menuTabRename: '重命名',
    menuTabDuplicate: '创建副本（复制已保存的文件）',
    menuTabSplitBeside: '左右分屏',
    menuTabCopyPath: '复制路径',
    menuTabCopyName: '复制文件名',
    menuTabReveal: '在文件夹中显示',
    menuTabOpenDefault: '使用默认应用打开',
    menuTabMoveLeft: '向左移动',
    menuTabMoveRight: '向右移动',
    menuTabCloseOthers: '关闭其他标签页',
    menuTabCloseRight: '关闭右侧标签页',
    menuTabCloseAll: '关闭所有标签页',
    menuTabReopen: '重新打开关闭的标签页',
    menuTabsNotShown: '未显示的标签',
    menuTabPin: '固定标签页（不休眠）',
    menuTabUnpin: '取消固定标签页',
    dlgAddFolderRoot: '添加文件夹到首页',
    watchdogTitle: '文档占用资源过高',
    watchdogBody:
      '“{title}” 已持续数分钟占用大量内存或 CPU（内存 {memory} MB，CPU {cpu}%）。可以继续等待，或关闭这个文档（有未保存的改动会先询问是否保存）。诊断信息已记录。', // public-hygiene: allow
    watchdogWait: '继续等待',
    watchdogClose: '关闭文档',
    watchdogIgnore: '本次不再提醒',
    watchdogSharedTitle: '多个文档占用资源过高',
    watchdogSharedBody:
      '{count} 个文档共用同一个渲染进程，已持续数分钟占用大量内存或 CPU（合计内存 {memory} MB，CPU {cpu}%）。可以继续等待，或关闭其中任意一个（有未保存的改动会先询问是否保存）。诊断信息已记录。', // public-hygiene: allow
    watchdogCloseNamed: '关闭“{title}”',
    rendererGoneTitle: '文档意外停止',
    rendererGoneBody:
      '“{title}” 意外关闭（{reason}）。很大的文档可能需要比这台电脑剩余更多的内存。可以重新打开再试，或关闭它。诊断信息已记录。', // public-hygiene: allow
    rendererGoneTaskLimit:
      '“{title}” 意外关闭（{reason}）。系统拒绝为 GenOffice 启动新线程，因为已达到任务数上限 {limit}。这个上限由系统或启动 GenOffice 的程序设置（cgroup pids.max / systemd TasksMax），并不是内存不足。在调高上限或关闭其他文档之前，重新打开还会失败。诊断信息已记录。', // public-hygiene: allow
    rendererGoneReopen: '重新打开',
    errFolderRootUnusable: '无法读取所选文件夹',
    menuFile: '文件',
    menuSectionNew: '新建',
    menuOpenInNewWindow: '在新窗口中打开',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: '未命名表格',
    untitledDoc: '未命名文档',
    untitledDeck: '未命名演示文稿',
    untitledMarkdown: '未命名 Markdown',
    untitledHtml: '未命名 HTML',
    untitledWhiteboard: '未命名白板',
    untitledPdf: '未命名 PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: '导出为 PDF…',
    menuExportImages: '导出为图片…',
    menuExportHtml: '导出为单文件 HTML…',
    menuOpenInDocs: '转换为 Docs 文档并打开',
    menuPrint: '打印…',
    menuOpen: '打开…',
    menuSave: '保存',
    menuSaveAs: '另存为…',
    menuClose: '关闭',
    menuEdit: '编辑',
    menuView: '视图',
    menuUiZoomIn: '界面放大',
    menuUiZoomOut: '界面缩小',
    menuUiZoomReset: '界面缩放重置为 100%',
    menuWindow: '窗口',
    menuHome: '首页',
    backToHome: '返回首页',
    dlgOpenTitle: '打开文件',
    filterSupported: '支持的文件',
    filterWord: 'Word 文档',
    filterExcel: 'Excel 工作簿',
    filterPpt: 'PowerPoint 演示文稿',
    filterMarkdown: '文本文件 (Markdown, TXT, JSON)',
    filterHtml: 'HTML 文档',
    filterWhiteboard: '白板文档',
    filterVisio: 'Visio 绘图',
    filterPdf: 'PDF 文档',
    errBadArgs: '参数无效',
    errBadName: '文件名不合法',
    errBadExtension: '这个扩展名不受支持，改了文件就打不开了',
    errMissing: '文件不存在',
    errExists: '同名文件已存在',
    errRenameFailed: '重命名失败',
    errPdfSaveAsFailed: '另存为 PDF 失败',
    errNewTabFailed: '新建文档失败',
    errDuplicateFailed: '复制文件失败',
    errUnsupportedExt: '暂不支持 .{ext} 类型',
    copySuffix: '副本',
    menuHelp: '帮助',
    menuUserGuide: '使用手册',
    thirdPartyNotices: '第三方软件声明',
    menuExportDocx: '导出为 Word…',
    btnCancel: '取消',
    pdfDocxFailedMsg: '导出为 Word 失败',
    pdfConvertFailedMsg: '导出为 Markdown / HTML 失败',
    pdfDocxBusyMsg: '正在转换中，请等待当前导出完成。',
    menuExportPptx: '导出为 PPT…',
    pdfPptxFailedMsg: '导出为 PPT 失败',
    pdfPptxBusyMsg: '正在转换中，请等待当前导出完成。',
    pdfPptxLocalScannedDetail: '本地转换已按图片保真导出各页，幻灯片中的文字不可编辑。',
    menuExportXlsx: '导出为 Excel…',
    pdfXlsxFailedMsg: '导出为 Excel 失败',
    pdfXlsxBusyMsg: '正在转换中，请等待当前导出完成。',
    pdfXlsxLocalScannedDetail: '扫描页无法转换为单元格，对应工作表中已写入提示行。',
    pdfXlsxLocalSkippedMsg: '部分页面未转换为单元格',
    pdfXlsxLocalSkippedDetail: '第 {pages} 页无法转换为单元格，对应工作表中已写入提示行。',
    pdfDocxLocalScannedMsg: '检测到扫描件',
    pdfMdLocalMissingMsg: 'Markdown 中缺少部分内容',
    pdfMdLocalScannedDetail: '未能识别出可编辑的文本，Markdown 文件没有可用内容。',
    pdfMdLocalDroppedDetail: '第 {pages} 页无法可靠重建，Markdown 不含图片，该页内容已缺失。',
    pdfDocxLocalScannedDetail: '本地转换已按图片保真导出各页，未能识别出可编辑的文本。',
    pdfDocxLocalDegradedMsg: '部分页面已按图片导出',
    pdfDocxLocalDegradedDetail: '第 {pages} 页版面无法可靠重建，已按整页图片保真导出。',
    pdfDocxLocalOcrMsg: '扫描页已转换为可编辑文本',
    pdfDocxLocalOcrDetail:
      '第 {pages} 页为扫描件，已通过本地 OCR 识别为可编辑文字，建议校对识别结果。',
    pdfDocxLocalEncryptedDetail: '此 PDF 已加密，未提供正确的密码，无法转换。',
    pdfDocxLocalUnsupportedEncDetail: '该文件使用证书加密或不支持的加密方式，无法转换。',
    pdfPwdTitle: '输入密码',
    pdfPwdPrompt: '此 PDF 已加密，请输入打开密码。',
    pdfPwdRetryPrompt: '密码不正确，请重试。',
    pdfPwdOk: '确定',
    pdfPwdVerifying: '正在验证密码…',
    pdfPwdLabel: '密码',
    pdfPwdPlaceholder: '输入打开密码',
    pdfPwdShow: '显示密码',
    pdfPwdHide: '隐藏密码',
    pdfDocxLocalCorruptDetail: '文件已损坏或不是有效的 PDF，无法转换。',
    dlgPickSaveDir: '选择默认保存位置',
    errSaveDirUnusable: '所选文件夹不可写，无法用作默认保存位置',
  },
  en: {
    menuTabSave: 'Save',
    menuTabVersions: 'Version History',
    menuTabSaveAs: 'Save As…',
    menuTabPrint: 'Print…',
    menuTabRename: 'Rename',
    menuTabDuplicate: 'Duplicate (copy the saved file)',
    menuTabSplitBeside: 'Split side by side',
    menuTabCopyPath: 'Copy path',
    menuTabCopyName: 'Copy file name',
    menuTabReveal: 'Show in folder',
    menuTabOpenDefault: 'Open with the default app',
    menuTabMoveLeft: 'Move left',
    menuTabMoveRight: 'Move right',
    menuTabCloseOthers: 'Close other tabs',
    menuTabCloseRight: 'Close tabs to the right',
    menuTabCloseAll: 'Close all tabs',
    menuTabReopen: 'Reopen closed tab',
    menuTabsNotShown: 'Tabs not shown',
    menuTabPin: 'Pin tab (keep loaded)',
    menuTabUnpin: 'Unpin tab',
    dlgAddFolderRoot: 'Add Folder to Home',
    watchdogTitle: 'Document is using too many resources',
    watchdogBody:
      '"{title}" has been using a lot of memory or CPU for several minutes ({memory} MB, {cpu}% CPU). You can keep waiting, or close the document (you will be asked to save unsaved changes first). Diagnostics have been recorded.',
    watchdogWait: 'Keep Waiting',
    watchdogClose: 'Close Document',
    watchdogIgnore: "Don't Remind Again",
    watchdogSharedTitle: 'Documents are using too many resources',
    watchdogSharedBody:
      '{count} open documents share one renderer, which has been using a lot of memory or CPU for several minutes ({memory} MB, {cpu}% CPU in total). You can keep waiting, or close any one of them (you will be asked to save unsaved changes first). Diagnostics have been recorded.',
    watchdogCloseNamed: 'Close “{title}”',
    rendererGoneTitle: 'A document stopped unexpectedly',
    rendererGoneBody:
      '“{title}” closed unexpectedly ({reason}). A very large document can need more memory than this computer has free. Reopen it to try again, or close it. Diagnostics have been recorded.',
    rendererGoneTaskLimit:
      '“{title}” closed unexpectedly ({reason}). The system refused to start new threads for GenOffice because a task limit of {limit} was reached. This limit is set on the system or by the program that launched GenOffice (cgroup pids.max / systemd TasksMax); the computer is not short of memory. Reopening will fail again until the limit is raised or other documents are closed. Diagnostics have been recorded.',
    rendererGoneReopen: 'Reopen',
    errFolderRootUnusable: 'The selected folder cannot be read',
    menuFile: 'File',
    menuSectionNew: 'New',
    menuView: 'View',
    menuUiZoomIn: 'Interface Zoom In',
    menuUiZoomOut: 'Interface Zoom Out',
    menuUiZoomReset: 'Reset Interface Zoom',
    menuOpenInNewWindow: 'Open in New Window',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Untitled Spreadsheet',
    untitledDoc: 'Untitled Document',
    untitledDeck: 'Untitled Presentation',
    untitledMarkdown: 'Untitled Markdown',
    untitledHtml: 'Untitled HTML',
    untitledWhiteboard: 'Untitled Whiteboard',
    untitledPdf: 'Untitled PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Export as PDF…',
    menuExportImages: 'Export as Images…',
    menuExportHtml: 'Export as Single-File HTML…',
    menuOpenInDocs: 'Convert and Open in Docs',
    menuPrint: 'Print…',
    menuOpen: 'Open…',
    menuSave: 'Save',
    menuSaveAs: 'Save As…',
    menuClose: 'Close',
    menuEdit: 'Edit',
    menuWindow: 'Window',
    menuHome: 'Home',
    backToHome: 'Back to Home',
    dlgOpenTitle: 'Open File',
    filterSupported: 'Supported Files',
    filterWord: 'Word Documents',
    filterExcel: 'Excel Workbooks',
    filterPpt: 'PowerPoint Presentations',
    filterMarkdown: 'Text Files (Markdown, TXT, JSON)',
    filterHtml: 'HTML Documents',
    filterWhiteboard: 'Whiteboard Documents',
    filterVisio: 'Visio Drawings',
    filterPdf: 'PDF Documents',
    errBadArgs: 'Invalid arguments',
    errBadName: 'Invalid file name',
    errBadExtension: 'That extension is not supported, and the file would no longer open',
    errMissing: 'File not found',
    errExists: 'A file with that name already exists',
    errRenameFailed: 'Rename failed',
    errPdfSaveAsFailed: 'Could not save the PDF copy',
    errNewTabFailed: 'Could not create the new document',
    errDuplicateFailed: 'Could not duplicate the file',
    errUnsupportedExt: '.{ext} files are not supported',
    copySuffix: 'copy',
    menuHelp: 'Help',
    menuUserGuide: 'User Guide',
    thirdPartyNotices: 'Third-Party Notices',
    menuExportDocx: 'Export as Word…',
    btnCancel: 'Cancel',
    pdfDocxFailedMsg: 'Export as Word failed',
    pdfConvertFailedMsg: 'Export as Markdown / HTML failed',
    pdfDocxBusyMsg: 'A Word export is already in progress. Please wait for it to finish.',
    menuExportPptx: 'Export as PowerPoint…',
    pdfPptxFailedMsg: 'Export as PowerPoint failed',
    pdfPptxBusyMsg: 'An export is already in progress. Please wait for it to finish.',
    pdfPptxLocalScannedDetail:
      'Each page was exported as a full-page image; the text on the slides is not editable.',
    menuExportXlsx: 'Export as Excel…',
    pdfXlsxFailedMsg: 'Export as Excel failed',
    pdfXlsxBusyMsg: 'An export is already in progress. Please wait for it to finish.',
    pdfXlsxLocalScannedDetail:
      "Scanned pages cannot be converted to cells; each page's worksheet carries a notice row instead.",
    pdfXlsxLocalSkippedMsg: 'Some pages were not converted to cells',
    pdfXlsxLocalSkippedDetail:
      'Pages {pages} could not be converted to cells; their worksheets carry a notice row instead.',
    pdfDocxLocalScannedMsg: 'Scanned document detected',
    pdfMdLocalMissingMsg: 'Some content is missing from the Markdown',
    pdfMdLocalScannedDetail:
      'No editable text could be recognized, so the Markdown file has no usable content.',
    pdfMdLocalDroppedDetail:
      'Page(s) {pages} could not be reliably reconstructed; Markdown cannot carry images, so their content is missing.',
    pdfDocxLocalScannedDetail:
      'The pages were exported as images to preserve their appearance; no editable text could be recognized.',
    pdfDocxLocalDegradedMsg: 'Some pages were exported as images',
    pdfDocxLocalDegradedDetail:
      'Page(s) {pages} could not be reliably reconstructed and were exported as full-page images.',
    pdfDocxLocalOcrMsg: 'Scanned pages converted to editable text',
    pdfDocxLocalOcrDetail:
      'Page(s) {pages} were scans; their text was recovered with on-device OCR. Please proofread the result.',
    pdfDocxLocalEncryptedDetail:
      'This PDF is encrypted and could not be opened without the correct password.',
    pdfDocxLocalUnsupportedEncDetail:
      'This PDF uses certificate-based or otherwise unsupported encryption and cannot be converted.',
    pdfPwdTitle: 'Enter Password',
    pdfPwdPrompt: 'This PDF is encrypted. Enter the password to open it.',
    pdfPwdRetryPrompt: 'Incorrect password. Please try again.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Verifying password…',
    pdfPwdLabel: 'Password',
    pdfPwdPlaceholder: 'Enter the open password',
    pdfPwdShow: 'Show password',
    pdfPwdHide: 'Hide password',
    pdfDocxLocalCorruptDetail: 'The file is damaged or not a valid PDF and cannot be converted.',
    dlgPickSaveDir: 'Choose Default Save Location',
    errSaveDirUnusable:
      'The selected folder is not writable and cannot be used as the default save location',
  },
  vi: {
    menuTabSave: 'Lưu',
    menuTabVersions: 'Lịch sử phiên bản',
    menuTabSaveAs: 'Lưu thành…',
    menuTabPrint: 'In…',
    menuTabRename: 'Đổi tên',
    menuTabDuplicate: 'Nhân bản (sao chép file đã lưu)',
    menuTabSplitBeside: 'Chia đôi màn hình',
    menuTabCopyPath: 'Sao chép đường dẫn',
    menuTabCopyName: 'Sao chép tên file',
    menuTabReveal: 'Mở thư mục chứa file',
    menuTabOpenDefault: 'Mở bằng ứng dụng mặc định',
    menuTabMoveLeft: 'Dời sang trái',
    menuTabMoveRight: 'Dời sang phải',
    menuTabCloseOthers: 'Đóng các thẻ khác',
    menuTabCloseRight: 'Đóng các thẻ bên phải',
    menuTabCloseAll: 'Đóng tất cả các thẻ',
    menuTabReopen: 'Mở lại thẻ vừa đóng',
    menuTabsNotShown: 'Thẻ chưa hiển thị',
    menuTabPin: 'Ghim thẻ (luôn tải)',
    menuTabUnpin: 'Bỏ ghim thẻ',
    dlgAddFolderRoot: 'Thêm thư mục vào Trang chủ',
    watchdogTitle: 'Tài liệu đang dùng quá nhiều tài nguyên',
    watchdogBody:
      '"{title}" đã dùng nhiều bộ nhớ hoặc CPU trong vài phút ({memory} MB, {cpu}% CPU). Bạn có thể tiếp tục chờ hoặc đóng tài liệu này (sẽ hỏi lưu các thay đổi chưa lưu trước). Thông tin chẩn đoán đã được ghi lại.',
    watchdogWait: 'Tiếp tục chờ',
    watchdogClose: 'Đóng tài liệu',
    watchdogIgnore: 'Không nhắc lại nữa',
    watchdogSharedTitle: 'Nhiều tài liệu đang dùng quá nhiều tài nguyên',
    watchdogSharedBody:
      '{count} tài liệu đang mở dùng chung một trình kết xuất, đã dùng nhiều bộ nhớ hoặc CPU trong vài phút (tổng {memory} MB, {cpu}% CPU). Bạn có thể tiếp tục chờ hoặc đóng bất kỳ tài liệu nào trong số đó (sẽ hỏi lưu các thay đổi chưa lưu trước). Thông tin chẩn đoán đã được ghi lại.',
    watchdogCloseNamed: 'Đóng "{title}"',
    rendererGoneTitle: 'Tài liệu đã dừng đột ngột',
    rendererGoneBody:
      '“{title}” đã đóng đột ngột ({reason}). Một tài liệu rất lớn có thể cần nhiều bộ nhớ hơn mức máy tính này còn trống. Hãy mở lại để thử lần nữa hoặc đóng nó. Thông tin chẩn đoán đã được ghi lại.',
    rendererGoneTaskLimit:
      '“{title}” đã đóng đột ngột ({reason}). Hệ thống từ chối khởi tạo luồng mới cho GenOffice vì đã chạm giới hạn {limit} tác vụ. Giới hạn này do hệ thống hoặc chương trình khởi chạy GenOffice đặt ra (cgroup pids.max / systemd TasksMax); máy tính không thiếu bộ nhớ. Mở lại sẽ tiếp tục thất bại cho đến khi nâng giới hạn hoặc đóng các tài liệu khác. Thông tin chẩn đoán đã được ghi lại.',
    rendererGoneReopen: 'Mở lại',
    errFolderRootUnusable: 'Không thể đọc thư mục đã chọn',
    menuFile: 'Tệp',
    menuSectionNew: 'Mới',
    menuOpenInNewWindow: 'Mở trong cửa sổ mới',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Bảng tính chưa có tiêu đề',
    untitledDoc: 'Tài liệu chưa có tiêu đề',
    untitledDeck: 'Bản trình bày chưa có tiêu đề',
    untitledMarkdown: 'Markdown chưa có tiêu đề',
    untitledHtml: 'HTML chưa có tiêu đề',
    untitledWhiteboard: 'Bảng trắng chưa có tiêu đề',
    untitledPdf: 'PDF chưa có tiêu đề',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Xuất dưới dạng PDF…',
    menuExportImages: 'Xuất dưới dạng hình ảnh…',
    menuExportHtml: 'Xuất dưới dạng HTML một tệp…',
    menuOpenInDocs: 'Chuyển đổi và mở trong Docs',
    menuPrint: 'In…',
    menuOpen: 'Mở…',
    menuSave: 'Lưu',
    menuSaveAs: 'Lưu dưới dạng…',
    menuClose: 'Đóng',
    menuEdit: 'Chỉnh sửa',
    menuView: 'Xem',
    menuUiZoomIn: 'Phóng to giao diện',
    menuUiZoomOut: 'Thu nhỏ giao diện',
    menuUiZoomReset: 'Đặt lại mức phóng giao diện về 100%',
    menuWindow: 'Cửa sổ',
    menuHome: 'Trang chủ',
    backToHome: 'Quay lại Trang chủ',
    dlgOpenTitle: 'Mở tệp',
    filterSupported: 'Các tệp được hỗ trợ',
    filterWord: 'Tài liệu Word',
    filterExcel: 'Sổ làm việc Excel',
    filterPpt: 'Bản trình bày PowerPoint',
    filterMarkdown: 'Tệp văn bản (Markdown, TXT, JSON)',
    filterHtml: 'Tài liệu HTML',
    filterWhiteboard: 'Tài liệu bảng trắng',
    filterVisio: 'Bản vẽ Visio',
    filterPdf: 'Tài liệu PDF',
    errBadArgs: 'Đối số không hợp lệ',
    errBadName: 'Tên tệp không hợp lệ',
    errBadExtension: 'Phần mở rộng đó không được hỗ trợ và tệp sẽ không còn mở được',
    errMissing: 'Không tìm thấy tệp',
    errExists: 'Một tệp có tên đó đã tồn tại',
    errRenameFailed: 'Đổi tên thất bại',
    errPdfSaveAsFailed: 'Không thể lưu bản sao PDF',
    errNewTabFailed: 'Không thể tạo tài liệu mới',
    errDuplicateFailed: 'Không thể nhân bản tệp',
    errUnsupportedExt: 'Tệp .{ext} không được hỗ trợ',
    copySuffix: 'bản sao',
    menuHelp: 'Trợ giúp',
    menuUserGuide: 'Hướng dẫn sử dụng',
    thirdPartyNotices: 'Thông báo của bên thứ ba',
    menuExportDocx: 'Xuất dưới dạng Word…',
    btnCancel: 'Hủy',
    pdfDocxFailedMsg: 'Xuất dưới dạng Word thất bại',
    pdfConvertFailedMsg: 'Xuất dưới dạng Markdown / HTML thất bại',
    pdfDocxBusyMsg: 'Một tác vụ xuất Word đang được tiến hành. Vui lòng đợi tác vụ hoàn tất.',
    menuExportPptx: 'Xuất dưới dạng PowerPoint…',
    pdfPptxFailedMsg: 'Xuất dưới dạng PowerPoint thất bại',
    pdfPptxBusyMsg: 'Một tác vụ xuất đang được tiến hành. Vui lòng đợi tác vụ hoàn tất.',
    pdfPptxLocalScannedDetail:
      'Mỗi trang đã được xuất dưới dạng hình ảnh toàn trang; văn bản trên các trang trình bày không thể chỉnh sửa.',
    menuExportXlsx: 'Xuất dưới dạng Excel…',
    pdfXlsxFailedMsg: 'Xuất dưới dạng Excel thất bại',
    pdfXlsxBusyMsg: 'Một tác vụ xuất đang được tiến hành. Vui lòng đợi tác vụ hoàn tất.',
    pdfXlsxLocalScannedDetail:
      'Các trang quét không thể chuyển đổi thành các ô; thay vào đó, trang tính của mỗi trang có một hàng thông báo.',
    pdfXlsxLocalSkippedMsg: 'Một số trang không được chuyển đổi thành ô',
    pdfXlsxLocalSkippedDetail:
      'Các trang {pages} không thể chuyển đổi thành ô; thay vào đó bảng tính của chúng có một hàng thông báo.',
    pdfDocxLocalScannedMsg: 'Phát hiện tài liệu quét',
    pdfMdLocalMissingMsg: 'Markdown thiếu một phần nội dung',
    pdfMdLocalScannedDetail:
      'Không nhận dạng được văn bản có thể chỉnh sửa, tệp Markdown không có nội dung sử dụng được.',
    pdfMdLocalDroppedDetail:
      'Trang {pages} không thể tái dựng đáng tin cậy; Markdown không chứa được hình ảnh nên nội dung các trang này bị thiếu.',
    pdfDocxLocalScannedDetail:
      'Các trang được xuất dưới dạng hình ảnh để bảo toàn giao diện; không nhận dạng được văn bản có thể chỉnh sửa.',
    pdfDocxLocalDegradedMsg: 'Một số trang được xuất dưới dạng hình ảnh',
    pdfDocxLocalDegradedDetail:
      '(Các) trang {pages} không thể tái cấu trúc đáng tin cậy và đã được xuất dưới dạng hình ảnh toàn trang.',
    pdfDocxLocalOcrMsg: 'Các trang quét đã được chuyển đổi thành văn bản có thể chỉnh sửa',
    pdfDocxLocalOcrDetail:
      '(Các) trang {pages} là bản quét; văn bản của chúng đã được phục hồi bằng OCR trên thiết bị. Vui lòng kiểm tra lại kết quả.',
    pdfDocxLocalEncryptedDetail:
      'Tệp PDF này đã được mã hóa và không thể mở nếu không có mật khẩu chính xác.',
    pdfDocxLocalUnsupportedEncDetail:
      'Tệp PDF này sử dụng mã hóa dựa trên chứng thư số hoặc mã hóa không được hỗ trợ khác và không thể chuyển đổi.',
    pdfPwdTitle: 'Nhập mật khẩu',
    pdfPwdPrompt: 'Tệp PDF này đã được mã hóa. Nhập mật khẩu để mở.',
    pdfPwdRetryPrompt: 'Mật khẩu không chính xác. Vui lòng thử lại.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Đang xác minh mật khẩu…',
    pdfPwdLabel: 'Mật khẩu',
    pdfPwdPlaceholder: 'Nhập mật khẩu để mở',
    pdfPwdShow: 'Hiện mật khẩu',
    pdfPwdHide: 'Ẩn mật khẩu',
    pdfDocxLocalCorruptDetail:
      'Tệp bị hỏng hoặc không phải là tệp PDF hợp lệ và không thể chuyển đổi.',
    dlgPickSaveDir: 'Chọn vị trí lưu mặc định',
    errSaveDirUnusable: 'Thư mục đã chọn không thể ghi và không thể dùng làm vị trí lưu mặc định',
  },
  tr: {
    menuTabSave: 'Kaydet',
    menuTabVersions: 'Sürüm Geçmişi',
    menuTabSaveAs: 'Farklı Kaydet…',
    menuTabPrint: 'Yazdır…',
    menuTabRename: 'Yeniden Adlandır',
    menuTabDuplicate: 'Çoğalt (kayıtlı dosyayı kopyala)',
    menuTabSplitBeside: 'Yan yana böl',
    menuTabCopyPath: 'Yolu kopyala',
    menuTabCopyName: 'Dosya adını kopyala',
    menuTabReveal: 'Klasörde göster',
    menuTabOpenDefault: 'Varsayılan uygulamayla aç',
    menuTabMoveLeft: 'Sola taşı',
    menuTabMoveRight: 'Sağa taşı',
    menuTabCloseOthers: 'Diğer sekmeleri kapat',
    menuTabCloseRight: 'Sağdaki sekmeleri kapat',
    menuTabCloseAll: 'Tüm sekmeleri kapat',
    menuTabReopen: 'Kapatılan sekmeyi yeniden aç',
    menuTabsNotShown: 'Gösterilmeyen sekmeler',
    menuTabPin: 'Sekmeyi sabitle (yüklü tut)',
    menuTabUnpin: 'Sekme sabitlemesini kaldır',
    dlgAddFolderRoot: 'Ana Sayfaya Klasör Ekle',
    watchdogTitle: 'Belge çok fazla kaynak kullanıyor',
    watchdogBody:
      '"{title}" birkaç dakikadır çok fazla bellek veya CPU kullanıyor ({memory} MB, %{cpu} CPU). Beklemeye devam edebilir ya da belgeyi kapatabilirsiniz (önce kaydedilmemiş değişiklikleri kaydetmeniz istenecek). Tanılama bilgileri kaydedildi.',
    watchdogWait: 'Beklemeye Devam Et',
    watchdogClose: 'Belgeyi Kapat',
    watchdogIgnore: 'Bir Daha Hatırlatma',
    watchdogSharedTitle: 'Belgeler çok fazla kaynak kullanıyor',
    watchdogSharedBody:
      'Açık {count} belge aynı işleyiciyi paylaşıyor ve birkaç dakikadır çok fazla bellek veya CPU kullanıyor (toplam {memory} MB, %{cpu} CPU). Beklemeye devam edebilir ya da bunlardan herhangi birini kapatabilirsiniz (önce kaydedilmemiş değişiklikleri kaydetmeniz istenecek). Tanılama bilgileri kaydedildi.',
    watchdogCloseNamed: '"{title}" belgesini kapat',
    rendererGoneTitle: 'Bir belge beklenmedik şekilde durdu',
    rendererGoneBody:
      '“{title}” beklenmedik şekilde kapandı ({reason}). Çok büyük bir belge, bu bilgisayarın boş belleğinden fazlasına ihtiyaç duyabilir. Yeniden denemek için tekrar açın veya kapatın. Tanılama bilgileri kaydedildi.',
    rendererGoneTaskLimit:
      '“{title}” beklenmedik şekilde kapandı ({reason}). {limit} görevlik sınıra ulaşıldığı için sistem GenOffice için yeni iş parçacığı başlatmayı reddetti. Bu sınırı sistem veya GenOffice’i başlatan program belirler (cgroup pids.max / systemd TasksMax); bilgisayarın belleği yetersiz değil. Sınır yükseltilene veya başka belgeler kapatılana kadar yeniden açmak yine başarısız olur. Tanılama bilgileri kaydedildi.',
    rendererGoneReopen: 'Yeniden Aç',
    errFolderRootUnusable: 'Seçilen klasör okunamıyor',
    menuFile: 'Dosya',
    menuSectionNew: 'Yeni',
    menuView: 'Görünüm',
    menuUiZoomIn: 'Arayüzü Yakınlaştır',
    menuUiZoomOut: 'Arayüzü Uzaklaştır',
    menuUiZoomReset: 'Arayüz Yakınlaştırmasını Sıfırla',
    menuOpenInNewWindow: 'Yeni Pencerede Aç',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Adsız Elektronik Tablo',
    untitledDoc: 'Adsız Belge',
    untitledDeck: 'Adsız Sunu',
    untitledMarkdown: 'Adsız Markdown',
    untitledHtml: 'Adsız HTML',
    untitledWhiteboard: 'Adsız Beyaz Tahta',
    untitledPdf: 'Adsız PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'PDF Olarak Dışa Aktar…',
    menuExportImages: 'Görüntü Olarak Dışa Aktar…',
    menuExportHtml: 'Tek Dosyalı HTML Olarak Dışa Aktar…',
    menuOpenInDocs: 'Dönüştür ve Docs ile Aç',
    menuPrint: 'Yazdır…',
    menuOpen: 'Aç…',
    menuSave: 'Kaydet',
    menuSaveAs: 'Farklı Kaydet…',
    menuClose: 'Kapat',
    menuEdit: 'Düzenle',
    menuWindow: 'Pencere',
    menuHome: 'Ana Sayfa',
    backToHome: 'Ana Sayfaya Dön',
    dlgOpenTitle: 'Dosya Aç',
    filterSupported: 'Desteklenen Dosyalar',
    filterWord: 'Word Belgeleri',
    filterExcel: 'Excel Çalışma Kitapları',
    filterPpt: 'PowerPoint Sunuları',
    filterMarkdown: 'Metin Dosyaları (Markdown, TXT, JSON)',
    filterHtml: 'HTML Belgeleri',
    filterWhiteboard: 'Beyaz Tahta Belgeleri',
    filterVisio: 'Visio Çizimleri',
    filterPdf: 'PDF Belgeleri',
    errBadArgs: 'Geçersiz bağımsız değişkenler',
    errBadName: 'Geçersiz dosya adı',
    errBadExtension: 'Bu uzantı desteklenmiyor ve dosya bir daha açılamaz',
    errMissing: 'Dosya bulunamadı',
    errExists: 'Bu adda bir dosya zaten var',
    errRenameFailed: 'Yeniden adlandırma başarısız oldu',
    errPdfSaveAsFailed: 'PDF kopyası kaydedilemedi',
    errNewTabFailed: 'Yeni belge oluşturulamadı',
    errDuplicateFailed: 'Dosya çoğaltılamadı',
    errUnsupportedExt: '.{ext} dosyaları desteklenmiyor',
    copySuffix: 'kopya',
    menuHelp: 'Yardım',
    menuUserGuide: 'Kullanım Kılavuzu',
    thirdPartyNotices: 'Üçüncü Taraf Bildirimleri',
    menuExportDocx: 'Word Olarak Dışa Aktar…',
    btnCancel: 'İptal',
    pdfDocxFailedMsg: 'Word olarak dışa aktarma başarısız oldu',
    pdfConvertFailedMsg: 'Markdown / HTML olarak dışa aktarma başarısız oldu',
    pdfDocxBusyMsg: 'Zaten bir Word dışa aktarma işlemi sürüyor. Lütfen bitmesini bekleyin.',
    menuExportPptx: 'PowerPoint Olarak Dışa Aktar…',
    pdfPptxFailedMsg: 'PowerPoint olarak dışa aktarma başarısız oldu',
    pdfPptxBusyMsg: 'Zaten bir dışa aktarma işlemi sürüyor. Lütfen bitmesini bekleyin.',
    pdfPptxLocalScannedDetail:
      'Her sayfa tam sayfa görüntü olarak dışa aktarıldı; slaytlardaki metin düzenlenemez.',
    menuExportXlsx: 'Excel Olarak Dışa Aktar…',
    pdfXlsxFailedMsg: 'Excel olarak dışa aktarma başarısız oldu',
    pdfXlsxBusyMsg: 'Zaten bir dışa aktarma işlemi sürüyor. Lütfen bitmesini bekleyin.',
    pdfXlsxLocalScannedDetail:
      'Taranmış sayfalar hücrelere dönüştürülemez; bunun yerine her sayfanın çalışma sayfasında bir bildirim satırı bulunur.',
    pdfXlsxLocalSkippedMsg: 'Bazı sayfalar hücrelere dönüştürülmedi',
    pdfXlsxLocalSkippedDetail:
      '{pages} numaralı sayfalar hücrelere dönüştürülemedi; bunun yerine çalışma sayfalarında bir bildirim satırı bulunur.',
    pdfDocxLocalScannedMsg: 'Taranmış belge algılandı',
    pdfMdLocalMissingMsg: 'Markdown dosyasında bazı içerikler eksik',
    pdfMdLocalScannedDetail:
      'Düzenlenebilir metin tanınamadığından Markdown dosyasında kullanılabilir içerik yok.',
    pdfMdLocalDroppedDetail:
      '{pages} numaralı sayfa(lar) güvenilir biçimde yeniden oluşturulamadı; Markdown görüntü taşıyamadığından içerikleri eksik.',
    pdfDocxLocalScannedDetail:
      'Sayfalar görünümlerini korumak için görüntü olarak dışa aktarıldı; düzenlenebilir metin tanınamadı.',
    pdfDocxLocalDegradedMsg: 'Bazı sayfalar görüntü olarak dışa aktarıldı',
    pdfDocxLocalDegradedDetail:
      '{pages} numaralı sayfa(lar) güvenilir biçimde yeniden oluşturulamadı ve tam sayfa görüntü olarak dışa aktarıldı.',
    pdfDocxLocalOcrMsg: 'Taranmış sayfalar düzenlenebilir metne dönüştürüldü',
    pdfDocxLocalOcrDetail:
      '{pages} numaralı sayfa(lar) taramaydı; metinleri cihaz üzerinde OCR ile kurtarıldı. Lütfen sonucu gözden geçirin.',
    pdfDocxLocalEncryptedDetail: 'Bu PDF şifreli ve doğru parola olmadan açılamadı.',
    pdfDocxLocalUnsupportedEncDetail:
      'Bu PDF sertifika tabanlı veya desteklenmeyen başka bir şifreleme kullanıyor ve dönüştürülemez.',
    pdfPwdTitle: 'Parola Girin',
    pdfPwdPrompt: 'Bu PDF şifreli. Açmak için parolayı girin.',
    pdfPwdRetryPrompt: 'Parola yanlış. Lütfen yeniden deneyin.',
    pdfPwdOk: 'Tamam',
    pdfPwdVerifying: 'Parola doğrulanıyor…',
    pdfPwdLabel: 'Parola',
    pdfPwdPlaceholder: 'Açma parolasını girin',
    pdfPwdShow: 'Parolayı göster',
    pdfPwdHide: 'Parolayı gizle',
    pdfDocxLocalCorruptDetail: 'Dosya bozuk veya geçerli bir PDF değil ve dönüştürülemez.',
    dlgPickSaveDir: 'Varsayılan Kayıt Konumunu Seçin',
    errSaveDirUnusable:
      'Seçilen klasör yazılabilir değil ve varsayılan kayıt konumu olarak kullanılamaz',
  },
  hu: {
    menuTabSave: 'Mentés',
    menuTabVersions: 'Verzióelőzmények',
    menuTabSaveAs: 'Mentés másként…',
    menuTabPrint: 'Nyomtatás…',
    menuTabRename: 'Átnevezés',
    menuTabDuplicate: 'Duplikálás (a mentett fájl másolása)',
    menuTabSplitBeside: 'Felosztás egymás mellett',
    menuTabCopyPath: 'Elérési út másolása',
    menuTabCopyName: 'Fájlnév másolása',
    menuTabReveal: 'Megjelenítés a mappában',
    menuTabOpenDefault: 'Megnyitás az alapértelmezett alkalmazással',
    menuTabMoveLeft: 'Mozgatás balra',
    menuTabMoveRight: 'Mozgatás jobbra',
    menuTabCloseOthers: 'Többi lap bezárása',
    menuTabCloseRight: 'Jobbra lévő lapok bezárása',
    menuTabCloseAll: 'Az összes lap bezárása',
    menuTabReopen: 'Bezárt lap újranyitása',
    menuTabsNotShown: 'Nem látható lapok',
    menuTabPin: 'Lap rögzítése (betöltve marad)',
    menuTabUnpin: 'Lap rögzítésének feloldása',
    dlgAddFolderRoot: 'Mappa hozzáadása a kezdőképernyőhöz',
    watchdogTitle: 'A dokumentum túl sok erőforrást használ',
    watchdogBody:
      'A(z) „{title}” már több perce jelentős memória- vagy CPU-használatot mutat ({memory} MB, {cpu}% CPU). Várhatsz tovább, vagy bezárhatod a dokumentumot (a bezárás előtt megkérdezzük az elmentetlen módosítások mentését). A diagnosztikai adatok rögzítésre kerültek.',
    watchdogWait: 'Várakozás folytatása',
    watchdogClose: 'Dokumentum bezárása',
    watchdogIgnore: 'Ne emlékeztessen többé',
    watchdogSharedTitle: 'A dokumentumok túl sok erőforrást használnak',
    watchdogSharedBody:
      '{count} megnyitott dokumentum ugyanazt a renderelőt használja, amely már több perce jelentős memória- vagy CPU-használatot mutat (összesen {memory} MB, {cpu}% CPU). Várhatsz tovább, vagy bezárhatod bármelyiket (a bezárás előtt megkérdezzük az elmentetlen módosítások mentését). A diagnosztikai adatok rögzítésre kerültek.',
    watchdogCloseNamed: '„{title}” bezárása',
    rendererGoneTitle: 'Egy dokumentum váratlanul leállt',
    rendererGoneBody:
      '„{title}” váratlanul bezárult ({reason}). Egy nagyon nagy dokumentumnak több memória kellhet, mint amennyi ezen a gépen szabad. Nyissa meg újra, vagy zárja be. A diagnosztikai adatok rögzítve.',
    rendererGoneTaskLimit:
      '„{title}” váratlanul bezárult ({reason}). A rendszer nem engedett új szálakat indítani a GenOffice számára, mert elérte a {limit} feladatos korlátot. Ezt a korlátot a rendszer vagy a GenOffice-t indító program állítja be (cgroup pids.max / systemd TasksMax); a gépen nem a memória fogyott el. Az újranyitás mindaddig sikertelen lesz, amíg a korlátot meg nem emelik, vagy más dokumentumokat be nem zárnak. A diagnosztikai adatok rögzítve.',
    rendererGoneReopen: 'Újranyitás',
    errFolderRootUnusable: 'A kijelölt mappa nem olvasható',
    menuFile: 'Fájl',
    menuSectionNew: 'Új',
    menuView: 'Nézet',
    menuUiZoomIn: 'Felület nagyítása',
    menuUiZoomOut: 'Felület kicsinyítése',
    menuUiZoomReset: 'Felületi nagyítás visszaállítása',
    menuOpenInNewWindow: 'Megnyitás új ablakban',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Névtelen táblázat',
    untitledDoc: 'Névtelen dokumentum',
    untitledDeck: 'Névtelen bemutató',
    untitledMarkdown: 'Névtelen Markdown',
    untitledHtml: 'Névtelen HTML',
    untitledWhiteboard: 'Névtelen rajztábla',
    untitledPdf: 'Névtelen PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Exportálás PDF-ként…',
    menuExportImages: 'Exportálás képként…',
    menuExportHtml: 'Exportálás egyetlen HTML-fájlként…',
    menuOpenInDocs: 'Átalakítás és megnyitás a Docsban',
    menuPrint: 'Nyomtatás…',
    menuOpen: 'Megnyitás…',
    menuSave: 'Mentés',
    menuSaveAs: 'Mentés másként…',
    menuClose: 'Bezárás',
    menuEdit: 'Szerkesztés',
    menuWindow: 'Ablak',
    menuHome: 'Kezdőképernyő',
    backToHome: 'Vissza a kezdőképernyőre',
    dlgOpenTitle: 'Fájl megnyitása',
    filterSupported: 'Támogatott fájlok',
    filterWord: 'Word-dokumentumok',
    filterExcel: 'Excel-munkafüzetek',
    filterPpt: 'PowerPoint-bemutatók',
    filterMarkdown: 'Szöveges fájlok (Markdown, TXT, JSON)',
    filterHtml: 'HTML-dokumentumok',
    filterWhiteboard: 'Rajztábla-dokumentumok',
    filterVisio: 'Visio-rajzok',
    filterPdf: 'PDF-dokumentumok',
    errBadArgs: 'Érvénytelen argumentumok',
    errBadName: 'Érvénytelen fájlnév',
    errBadExtension: 'Ez a kiterjesztés nem támogatott, és a fájl a továbbiakban nem nyílna meg',
    errMissing: 'A fájl nem található',
    errExists: 'Már létezik ilyen nevű fájl',
    errRenameFailed: 'Az átnevezés nem sikerült',
    errPdfSaveAsFailed: 'Nem sikerült menteni a PDF-másolatot',
    errNewTabFailed: 'Nem sikerült létrehozni az új dokumentumot',
    errDuplicateFailed: 'Nem sikerült másolatot készíteni a fájlról',
    errUnsupportedExt: 'A .{ext} kiterjesztésű fájlok nem támogatottak',
    copySuffix: 'másolat',
    menuHelp: 'Súgó',
    menuUserGuide: 'Felhasználói útmutató',
    thirdPartyNotices: 'Harmadik felek közleményei',
    menuExportDocx: 'Exportálás Word formátumba…',
    btnCancel: 'Mégse',
    pdfDocxFailedMsg: 'Nem sikerült az exportálás Word formátumba',
    pdfConvertFailedMsg: 'Nem sikerült az exportálás Markdown / HTML formátumba',
    pdfDocxBusyMsg: 'Már folyamatban van egy Word-exportálás. Várj, amíg befejeződik.',
    menuExportPptx: 'Exportálás PowerPoint formátumba…',
    pdfPptxFailedMsg: 'Nem sikerült az exportálás PowerPoint formátumba',
    pdfPptxBusyMsg: 'Már folyamatban van egy exportálás. Várj, amíg befejeződik.',
    pdfPptxLocalScannedDetail:
      'Minden oldal teljes oldalas képként lett exportálva; a diákon lévő szöveg nem szerkeszthető.',
    menuExportXlsx: 'Exportálás Excel formátumba…',
    pdfXlsxFailedMsg: 'Nem sikerült az exportálás Excel formátumba',
    pdfXlsxBusyMsg: 'Már folyamatban van egy exportálás. Várj, amíg befejeződik.',
    pdfXlsxLocalScannedDetail:
      'A beolvasott oldalak nem alakíthatók cellákká; helyettük minden oldal munkalapján egy figyelmeztető sor szerepel.',
    pdfXlsxLocalSkippedMsg: 'Néhány oldalt nem sikerült cellákká alakítani',
    pdfXlsxLocalSkippedDetail:
      'Ezeket az oldalakat nem sikerült cellákká alakítani: {pages}; helyettük a munkalapjaikon egy figyelmeztető sor szerepel.',
    pdfDocxLocalScannedMsg: 'Beolvasott dokumentum észlelve',
    pdfMdLocalMissingMsg: 'A Markdownból hiányzik néhány tartalomrész',
    pdfMdLocalScannedDetail:
      'Nem volt felismerhető szerkeszthető szöveg, ezért a Markdown-fájl nem tartalmaz használható tartalmat.',
    pdfMdLocalDroppedDetail:
      'Ezeket az oldalakat nem sikerült megbízhatóan rekonstruálni: {pages}; a Markdown nem tud képeket tárolni, így a tartalmuk hiányzik.',
    pdfDocxLocalScannedDetail:
      'Az oldalakat a megjelenésük megőrzése érdekében képként exportáltuk; szerkeszthető szöveg nem volt felismerhető.',
    pdfDocxLocalDegradedMsg: 'Néhány oldal képként lett exportálva',
    pdfDocxLocalDegradedDetail:
      'Ezeket az oldalakat nem sikerült megbízhatóan rekonstruálni: {pages}; teljes oldalas képként lettek exportálva.',
    pdfDocxLocalOcrMsg: 'Beolvasott oldalak szerkeszthető szöveggé alakítva',
    pdfDocxLocalOcrDetail:
      'Ezek az oldalak beolvasottak voltak: {pages}; a szövegüket az eszközön végzett OCR-rel sikerült helyreállítani. Ellenőrizd az eredményt.',
    pdfDocxLocalEncryptedDetail:
      'Ez a PDF titkosított, és a helyes jelszó nélkül nem nyitható meg.',
    pdfDocxLocalUnsupportedEncDetail:
      'Ez a PDF tanúsítványalapú vagy más módon nem támogatott titkosítást használ, ezért nem alakítható át.',
    pdfPwdTitle: 'Jelszó megadása',
    pdfPwdPrompt: 'Ez a PDF titkosított. A megnyitáshoz add meg a jelszót.',
    pdfPwdRetryPrompt: 'Hibás jelszó. Próbáld újra.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Jelszó ellenőrzése…',
    pdfPwdLabel: 'Jelszó',
    pdfPwdPlaceholder: 'Add meg a megnyitási jelszót',
    pdfPwdShow: 'Jelszó megjelenítése',
    pdfPwdHide: 'Jelszó elrejtése',
    pdfDocxLocalCorruptDetail: 'A fájl sérült, vagy nem érvényes PDF, ezért nem alakítható át.',
    dlgPickSaveDir: 'Alapértelmezett mentési hely kiválasztása',
    errSaveDirUnusable:
      'A kiválasztott mappa nem írható, ezért nem használható alapértelmezett mentési helyként',
  },
  ja: {
    menuTabSave: '保存',
    menuTabVersions: 'バージョン履歴',
    menuTabSaveAs: '名前を付けて保存…',
    menuTabPrint: '印刷…',
    menuTabRename: '名前を変更',
    menuTabDuplicate: '複製（保存済みファイルのコピー）',
    menuTabSplitBeside: '左右に分割',
    menuTabCopyPath: 'パスをコピー',
    menuTabCopyName: 'ファイル名をコピー',
    menuTabReveal: 'フォルダーで表示',
    menuTabOpenDefault: '既定のアプリで開く',
    menuTabMoveLeft: '左へ移動',
    menuTabMoveRight: '右へ移動',
    menuTabCloseOthers: '他のタブを閉じる',
    menuTabCloseRight: '右側のタブを閉じる',
    menuTabCloseAll: 'すべてのタブを閉じる',
    menuTabReopen: '閉じたタブを再度開く',
    menuTabsNotShown: '表示されていないタブ',
    menuTabPin: 'タブをピン留め（スリープしない）',
    menuTabUnpin: 'タブのピン留めを解除',
    dlgAddFolderRoot: 'フォルダーをホームに追加',
    watchdogTitle: 'ドキュメントのリソース使用量が過大です',
    watchdogBody:
      '「{title}」が数分間にわたり大量のメモリまたは CPU を使用しています（メモリ {memory} MB、CPU {cpu}%）。そのまま待つか、このドキュメントを閉じることができます（未保存の変更がある場合は保存を確認します）。診断情報を記録しました。',
    watchdogWait: '待つ',
    watchdogClose: 'ドキュメントを閉じる',
    watchdogIgnore: '今回は再通知しない',
    watchdogSharedTitle: '複数のドキュメントのリソース使用量が過大です',
    watchdogSharedBody:
      '開いている {count} 個のドキュメントが同じレンダラーを共有しており、数分間にわたり大量のメモリまたは CPU を使用しています（合計メモリ {memory} MB、CPU {cpu}%）。そのまま待つか、いずれかを閉じることができます（未保存の変更がある場合は保存を確認します）。診断情報を記録しました。',
    watchdogCloseNamed: '「{title}」を閉じる',
    rendererGoneTitle: 'ドキュメントが予期せず停止しました',
    rendererGoneBody:
      '「{title}」が予期せず閉じました（{reason}）。非常に大きなドキュメントは、このコンピューターの空きメモリより多くを必要とする場合があります。もう一度開くか、閉じてください。診断情報を記録しました。',
    rendererGoneTaskLimit:
      '「{title}」が予期せず閉じました（{reason}）。タスク数の上限 {limit} に達したため、システムが GenOffice の新しいスレッドの開始を拒否しました。この上限はシステムまたは GenOffice を起動したプログラムが設定したもので（cgroup pids.max / systemd TasksMax）、メモリ不足ではありません。上限を引き上げるか他のドキュメントを閉じるまで、開き直しても再び失敗します。診断情報を記録しました。',
    rendererGoneReopen: 'もう一度開く',
    errFolderRootUnusable: '選択したフォルダーを読み取れません',
    menuFile: 'ファイル',
    menuSectionNew: '新規作成',
    menuOpenInNewWindow: '新しいウィンドウで開く',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: '無題のスプレッドシート',
    untitledDoc: '無題のドキュメント',
    untitledDeck: '無題のプレゼンテーション',
    untitledMarkdown: '無題の Markdown',
    untitledHtml: '無題の HTML',
    untitledWhiteboard: '無題のホワイトボード',
    untitledPdf: '無題の PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'PDF として書き出す…',
    menuExportImages: '画像としてエクスポート…',
    menuExportHtml: '単一ファイル HTML として書き出す…',
    menuOpenInDocs: 'Docs 文書に変換して開く',
    menuPrint: '印刷…',
    menuOpen: '開く…',
    menuSave: '保存',
    menuSaveAs: '名前を付けて保存…',
    menuClose: '閉じる',
    menuEdit: '編集',
    menuView: '表示',
    menuUiZoomIn: 'UI を拡大',
    menuUiZoomOut: 'UI を縮小',
    menuUiZoomReset: 'UI の拡大率を 100% にリセット',
    menuWindow: 'ウィンドウ',
    menuHome: 'ホーム',
    backToHome: 'ホームに戻る',
    dlgOpenTitle: 'ファイルを開く',
    filterSupported: '対応ファイル',
    filterWord: 'Word 文書',
    filterExcel: 'Excel ブック',
    filterPpt: 'PowerPoint プレゼンテーション',
    filterMarkdown: 'テキストファイル (Markdown, TXT, JSON)',
    filterHtml: 'HTML ドキュメント',
    filterWhiteboard: 'ホワイトボード ドキュメント',
    filterVisio: 'Visio 図面',
    filterPdf: 'PDF ドキュメント',
    errBadArgs: '引数が無効です',
    errBadName: 'ファイル名が無効です',
    errBadExtension: 'その拡張子はサポートされていないため、ファイルを開けなくなります',
    errMissing: 'ファイルが見つかりません',
    errExists: '同名のファイルが既に存在します',
    errRenameFailed: '名前の変更に失敗しました',
    errPdfSaveAsFailed: 'PDF のコピーを保存できませんでした',
    errNewTabFailed: '新規ドキュメントを作成できませんでした',
    errDuplicateFailed: 'ファイルを複製できませんでした',
    errUnsupportedExt: '.{ext} 形式には対応していません',
    copySuffix: 'コピー',
    menuHelp: 'ヘルプ',
    menuUserGuide: 'ユーザーガイド',
    thirdPartyNotices: 'サードパーティソフトウェアに関する通知',
    menuExportDocx: 'Word として書き出す…',
    btnCancel: 'キャンセル',
    pdfDocxFailedMsg: 'Word への書き出しに失敗しました',
    pdfConvertFailedMsg: 'Markdown / HTML への書き出しに失敗しました',
    pdfDocxBusyMsg: 'Word への書き出しが進行中です。完了までお待ちください。',
    menuExportPptx: 'PowerPoint として書き出す…',
    pdfPptxFailedMsg: 'PowerPoint への書き出しに失敗しました',
    pdfPptxBusyMsg: '変換が進行中です。現在の書き出しが完了するまでお待ちください。',
    pdfPptxLocalScannedDetail:
      '各ページは画像として書き出されたため、スライド内のテキストは編集できません。',
    menuExportXlsx: 'Excel として書き出す…',
    pdfXlsxFailedMsg: 'Excel への書き出しに失敗しました',
    pdfXlsxBusyMsg: '変換が進行中です。現在の書き出しが完了するまでお待ちください。',
    pdfXlsxLocalScannedDetail:
      'スキャンされたページはセルに変換できないため、各ページのワークシートに通知行を書き込みました。',
    pdfXlsxLocalSkippedMsg: '一部のページはセルに変換されませんでした',
    pdfXlsxLocalSkippedDetail:
      'ページ {pages} はセルに変換できなかったため、対応するワークシートに通知行を書き込みました。',
    pdfDocxLocalScannedMsg: 'スキャン文書を検出しました',
    pdfMdLocalMissingMsg: 'Markdown に一部の内容が含まれていません',
    pdfMdLocalScannedDetail:
      '編集可能なテキストを認識できなかったため、Markdown ファイルに利用できる内容がありません。',
    pdfMdLocalDroppedDetail:
      'ページ {pages} はレイアウトを確実に再構築できませんでした。Markdown は画像を保持できないため、これらのページの内容は含まれていません。',
    pdfDocxLocalScannedDetail:
      '見た目を保つため各ページを画像として書き出しました。編集可能なテキストは認識できませんでした。',
    pdfDocxLocalDegradedMsg: '一部のページを画像として書き出しました',
    pdfDocxLocalDegradedDetail:
      'ページ {pages} はレイアウトを正確に再構築できなかったため、ページ全体を画像として書き出しました。',
    pdfDocxLocalOcrMsg: 'スキャンページを編集可能なテキストに変換しました',
    pdfDocxLocalOcrDetail:
      'ページ {pages} はスキャン画像のため、ローカル OCR でテキストを復元しました。内容の確認をおすすめします。',
    pdfDocxLocalEncryptedDetail:
      'このPDFは暗号化されており、正しいパスワードがないため変換できませんでした。',
    pdfDocxLocalUnsupportedEncDetail:
      'このPDFは証明書ベースまたは未対応の暗号化方式を使用しているため、変換できません。',
    pdfPwdTitle: 'パスワードを入力',
    pdfPwdPrompt: 'このPDFは暗号化されています。開くためのパスワードを入力してください。',
    pdfPwdRetryPrompt: 'パスワードが正しくありません。もう一度お試しください。',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'パスワードを確認しています…',
    pdfPwdLabel: 'パスワード',
    pdfPwdPlaceholder: '開くパスワードを入力',
    pdfPwdShow: 'パスワードを表示',
    pdfPwdHide: 'パスワードを非表示',
    pdfDocxLocalCorruptDetail: 'ファイルが破損しているか有効なPDFではないため、変換できません。',
    dlgPickSaveDir: '既定の保存先を選択',
    errSaveDirUnusable:
      '選択したフォルダーは書き込みできないため、既定の保存先として使用できません',
  },
  ko: {
    menuTabSave: '저장',
    menuTabVersions: '버전 기록',
    menuTabSaveAs: '다른 이름으로 저장…',
    menuTabPrint: '인쇄…',
    menuTabRename: '이름 바꾸기',
    menuTabDuplicate: '복제(저장된 파일 복사)',
    menuTabSplitBeside: '나란히 분할',
    menuTabCopyPath: '경로 복사',
    menuTabCopyName: '파일 이름 복사',
    menuTabReveal: '폴더에서 표시',
    menuTabOpenDefault: '기본 앱으로 열기',
    menuTabMoveLeft: '왼쪽으로 이동',
    menuTabMoveRight: '오른쪽으로 이동',
    menuTabCloseOthers: '다른 탭 닫기',
    menuTabCloseRight: '오른쪽 탭 닫기',
    menuTabCloseAll: '모든 탭 닫기',
    menuTabReopen: '닫힌 탭 다시 열기',
    menuTabsNotShown: '표시되지 않은 탭',
    menuTabPin: '탭 고정(절전 안 함)',
    menuTabUnpin: '탭 고정 해제',
    dlgAddFolderRoot: '홈에 폴더 추가',
    watchdogTitle: '문서가 리소스를 과도하게 사용하고 있습니다',
    watchdogBody:
      '"{title}"이(가) 몇 분 동안 많은 메모리 또는 CPU를 사용하고 있습니다(메모리 {memory} MB, CPU {cpu}%). 계속 기다리거나 이 문서를 닫을 수 있습니다(저장되지 않은 변경 사항이 있으면 먼저 저장 여부를 묻습니다). 진단 정보가 기록되었습니다.',
    watchdogWait: '계속 기다리기',
    watchdogClose: '문서 닫기',
    watchdogIgnore: '다시 알리지 않음',
    watchdogSharedTitle: '여러 문서가 리소스를 과도하게 사용하고 있습니다',
    watchdogSharedBody:
      '열려 있는 문서 {count}개가 하나의 렌더러를 공유하며 몇 분 동안 많은 메모리 또는 CPU를 사용하고 있습니다(총 메모리 {memory} MB, CPU {cpu}%). 계속 기다리거나 원하는 문서를 닫을 수 있습니다(저장되지 않은 변경 사항이 있으면 먼저 저장 여부를 묻습니다). 진단 정보가 기록되었습니다.',
    watchdogCloseNamed: '"{title}" 닫기',
    rendererGoneTitle: '문서가 예기치 않게 중지됨',
    rendererGoneBody:
      '“{title}” 문서가 예기치 않게 닫혔습니다({reason}). 매우 큰 문서는 이 컴퓨터의 여유 메모리보다 많은 메모리가 필요할 수 있습니다. 다시 열어 시도하거나 닫으세요. 진단 정보가 기록되었습니다.',
    rendererGoneTaskLimit:
      '“{title}” 문서가 예기치 않게 닫혔습니다({reason}). 작업 수 제한 {limit}에 도달하여 시스템이 GenOffice의 새 스레드 시작을 거부했습니다. 이 제한은 시스템 또는 GenOffice를 실행한 프로그램이 설정한 것이며(cgroup pids.max / systemd TasksMax), 메모리가 부족한 것이 아닙니다. 제한을 높이거나 다른 문서를 닫기 전에는 다시 열어도 또 실패합니다. 진단 정보가 기록되었습니다.',
    rendererGoneReopen: '다시 열기',
    errFolderRootUnusable: '선택한 폴더를 읽을 수 없습니다',
    menuFile: '파일',
    menuSectionNew: '새로 만들기',
    menuOpenInNewWindow: '새 창에서 열기',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: '제목 없는 스프레드시트',
    untitledDoc: '제목 없는 문서',
    untitledDeck: '제목 없는 프레젠테이션',
    untitledMarkdown: '제목 없는 Markdown',
    untitledHtml: '제목 없는 HTML',
    untitledWhiteboard: '제목 없는 화이트보드',
    untitledPdf: '제목 없는 PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'PDF로 내보내기…',
    menuExportImages: '이미지로 내보내기…',
    menuExportHtml: '단일 파일 HTML로 내보내기…',
    menuOpenInDocs: 'Docs 문서로 변환하여 열기',
    menuPrint: '인쇄…',
    menuOpen: '열기…',
    menuSave: '저장',
    menuSaveAs: '다른 이름으로 저장…',
    menuClose: '닫기',
    menuEdit: '편집',
    menuView: '보기',
    menuUiZoomIn: 'UI 확대',
    menuUiZoomOut: 'UI 축소',
    menuUiZoomReset: 'UI 배율을 100%로 다시 설정',
    menuWindow: '창',
    menuHome: '홈',
    backToHome: '홈으로 돌아가기',
    dlgOpenTitle: '파일 열기',
    filterSupported: '지원되는 파일',
    filterWord: 'Word 문서',
    filterExcel: 'Excel 통합 문서',
    filterPpt: 'PowerPoint 프레젠테이션',
    filterMarkdown: '텍스트 파일 (Markdown, TXT, JSON)',
    filterHtml: 'HTML 문서',
    filterWhiteboard: '화이트보드 문서',
    filterVisio: 'Visio 드로잉',
    filterPdf: 'PDF 문서',
    errBadArgs: '잘못된 인수입니다',
    errBadName: '파일 이름이 잘못되었습니다',
    errBadExtension: '지원하지 않는 확장자이며 파일을 열 수 없게 됩니다',
    errMissing: '파일을 찾을 수 없습니다',
    errExists: '같은 이름의 파일이 이미 있습니다',
    errRenameFailed: '이름 바꾸기에 실패했습니다',
    errPdfSaveAsFailed: 'PDF 복사본을 저장할 수 없습니다',
    errNewTabFailed: '새 문서를 만들지 못했습니다',
    errDuplicateFailed: '파일을 복제할 수 없습니다',
    errUnsupportedExt: '.{ext} 형식은 지원되지 않습니다',
    copySuffix: '복사본',
    menuHelp: '도움말',
    menuUserGuide: '사용자 가이드',
    thirdPartyNotices: '타사 소프트웨어 고지',
    menuExportDocx: 'Word로 내보내기…',
    btnCancel: '취소',
    pdfDocxFailedMsg: 'Word로 내보내기 실패',
    pdfConvertFailedMsg: 'Markdown / HTML로 내보내기 실패',
    pdfDocxBusyMsg: 'Word 내보내기가 이미 진행 중입니다. 완료될 때까지 기다려 주세요.',
    menuExportPptx: 'PowerPoint로 내보내기…',
    pdfPptxFailedMsg: 'PowerPoint 내보내기 실패',
    pdfPptxBusyMsg: '변환이 진행 중입니다. 현재 내보내기가 완료될 때까지 기다려 주세요.',
    pdfPptxLocalScannedDetail:
      '각 페이지가 이미지로 내보내져 슬라이드의 텍스트를 편집할 수 없습니다.',
    menuExportXlsx: 'Excel로 내보내기…',
    pdfXlsxFailedMsg: 'Excel 내보내기 실패',
    pdfXlsxBusyMsg: '변환이 진행 중입니다. 현재 내보내기가 완료될 때까지 기다려 주세요.',
    pdfXlsxLocalScannedDetail:
      '스캔된 페이지는 셀로 변환할 수 없어 각 페이지의 워크시트에 알림 행을 기록했습니다.',
    pdfXlsxLocalSkippedMsg: '일부 페이지가 셀로 변환되지 않았습니다',
    pdfXlsxLocalSkippedDetail:
      '{pages} 페이지는 셀로 변환할 수 없어 해당 워크시트에 알림 행을 기록했습니다.',
    pdfDocxLocalScannedMsg: '스캔 문서가 감지되었습니다',
    pdfMdLocalMissingMsg: 'Markdown에 일부 내용이 빠져 있습니다',
    pdfMdLocalScannedDetail:
      '편집 가능한 텍스트를 인식하지 못해 Markdown 파일에 사용할 수 있는 내용이 없습니다.',
    pdfMdLocalDroppedDetail:
      '{pages} 페이지는 레이아웃을 안정적으로 재구성할 수 없었습니다. Markdown은 이미지를 담을 수 없어 해당 페이지의 내용이 빠져 있습니다.',
    pdfDocxLocalScannedDetail:
      '모양을 유지하기 위해 각 페이지를 이미지로 내보냈습니다. 편집 가능한 텍스트를 인식할 수 없었습니다.',
    pdfDocxLocalDegradedMsg: '일부 페이지가 이미지로 내보내졌습니다',
    pdfDocxLocalDegradedDetail:
      '{pages}쪽은 레이아웃을 안정적으로 재구성할 수 없어 전체 페이지 이미지로 내보냈습니다.',
    pdfDocxLocalOcrMsg: '스캔 페이지를 편집 가능한 텍스트로 변환했습니다',
    pdfDocxLocalOcrDetail:
      '{pages}페이지는 스캔 이미지로, 로컬 OCR로 텍스트를 복원했습니다. 결과를 검토해 주세요.',
    pdfDocxLocalEncryptedDetail:
      '이 PDF는 암호화되어 있으며 올바른 비밀번호가 없어 변환할 수 없습니다.',
    pdfDocxLocalUnsupportedEncDetail:
      '이 PDF는 인증서 기반이거나 지원되지 않는 암호화 방식을 사용하므로 변환할 수 없습니다.',
    pdfPwdTitle: '비밀번호 입력',
    pdfPwdPrompt: '이 PDF는 암호화되어 있습니다. 열기 위한 비밀번호를 입력하세요.',
    pdfPwdRetryPrompt: '비밀번호가 올바르지 않습니다. 다시 시도하세요.',
    pdfPwdOk: '확인',
    pdfPwdVerifying: '비밀번호 확인 중…',
    pdfPwdLabel: '암호',
    pdfPwdPlaceholder: '열기 암호 입력',
    pdfPwdShow: '암호 표시',
    pdfPwdHide: '암호 숨기기',
    pdfDocxLocalCorruptDetail: '파일이 손상되었거나 유효한 PDF가 아니어서 변환할 수 없습니다.',
    dlgPickSaveDir: '기본 저장 위치 선택',
    errSaveDirUnusable: '선택한 폴더에 쓸 수 없어 기본 저장 위치로 사용할 수 없습니다',
  },
  fr: {
    menuTabSave: 'Enregistrer',
    menuTabVersions: 'Historique des versions',
    menuTabSaveAs: 'Enregistrer sous…',
    menuTabPrint: 'Imprimer…',
    menuTabRename: 'Renommer',
    menuTabDuplicate: 'Dupliquer (copier le fichier enregistré)',
    menuTabSplitBeside: 'Afficher côte à côte',
    menuTabCopyPath: 'Copier le chemin',
    menuTabCopyName: 'Copier le nom du fichier',
    menuTabReveal: 'Afficher dans le dossier',
    menuTabOpenDefault: "Ouvrir avec l'application par défaut",
    menuTabMoveLeft: 'Déplacer vers la gauche',
    menuTabMoveRight: 'Déplacer vers la droite',
    menuTabCloseOthers: 'Fermer les autres onglets',
    menuTabCloseRight: 'Fermer les onglets à droite',
    menuTabCloseAll: 'Fermer tous les onglets',
    menuTabReopen: "Rouvrir l'onglet fermé",
    menuTabsNotShown: 'Onglets non affichés',
    menuTabPin: 'Épingler l’onglet (garder chargé)',
    menuTabUnpin: 'Désépingler l’onglet',
    dlgAddFolderRoot: "Ajouter un dossier à l'accueil",
    watchdogTitle: 'Le document consomme trop de ressources',
    watchdogBody:
      '« {title} » utilise beaucoup de mémoire ou de processeur depuis plusieurs minutes ({memory} Mo, {cpu} % CPU). Vous pouvez continuer à attendre ou fermer ce document (il vous sera d’abord demandé d’enregistrer les modifications non sauvegardées). Les diagnostics ont été enregistrés.',
    watchdogWait: 'Continuer d’attendre',
    watchdogClose: 'Fermer le document',
    watchdogIgnore: 'Ne plus rappeler',
    watchdogSharedTitle: 'Les documents consomment trop de ressources',
    watchdogSharedBody:
      '{count} documents ouverts partagent un même moteur de rendu, qui utilise beaucoup de mémoire ou de processeur depuis plusieurs minutes ({memory} Mo, {cpu} % CPU au total). Vous pouvez continuer à attendre ou fermer l’un d’eux (il vous sera d’abord demandé d’enregistrer les modifications non sauvegardées). Les diagnostics ont été enregistrés.',
    watchdogCloseNamed: 'Fermer « {title} »',
    rendererGoneTitle: 'Un document s’est arrêté de façon inattendue',
    rendererGoneBody:
      '« {title} » s’est fermé de façon inattendue ({reason}). Un très gros document peut demander plus de mémoire que cet ordinateur n’en a de libre. Rouvrez-le pour réessayer, ou fermez-le. Les diagnostics ont été enregistrés.',
    rendererGoneTaskLimit:
      '« {title} » s’est fermé de façon inattendue ({reason}). Le système a refusé de démarrer de nouveaux threads pour GenOffice, car la limite de {limit} tâches a été atteinte. Cette limite est fixée par le système ou par le programme qui a lancé GenOffice (cgroup pids.max / systemd TasksMax) ; l’ordinateur ne manque pas de mémoire. La réouverture échouera de nouveau tant que la limite n’aura pas été relevée ou que d’autres documents n’auront pas été fermés. Les diagnostics ont été enregistrés.',
    rendererGoneReopen: 'Rouvrir',
    errFolderRootUnusable: 'Le dossier sélectionné ne peut pas être lu',
    menuFile: 'Fichier',
    menuSectionNew: 'Nouveau',
    menuOpenInNewWindow: 'Ouvrir dans une nouvelle fenêtre',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Feuille de calcul sans titre',
    untitledDoc: 'Document sans titre',
    untitledDeck: 'Présentation sans titre',
    untitledMarkdown: 'Markdown sans titre',
    untitledHtml: 'HTML sans titre',
    untitledWhiteboard: 'Tableau blanc sans titre',
    untitledPdf: 'PDF sans titre',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Exporter en PDF…',
    menuExportImages: 'Exporter en images…',
    menuExportHtml: 'Exporter en HTML (fichier unique)…',
    menuOpenInDocs: 'Convertir et ouvrir dans Docs',
    menuPrint: 'Imprimer…',
    menuOpen: 'Ouvrir…',
    menuSave: 'Enregistrer',
    menuSaveAs: 'Enregistrer sous…',
    menuClose: 'Fermer',
    menuEdit: 'Édition',
    menuView: 'Affichage',
    menuUiZoomIn: "Agrandir l'interface",
    menuUiZoomOut: "Réduire l'interface",
    menuUiZoomReset: "Réinitialiser le zoom de l'interface à 100%",
    menuWindow: 'Fenêtre',
    menuHome: 'Accueil',
    backToHome: "Retour à l'accueil",
    dlgOpenTitle: 'Ouvrir un fichier',
    filterSupported: 'Fichiers pris en charge',
    filterWord: 'Documents Word',
    filterExcel: 'Classeurs Excel',
    filterPpt: 'Présentations PowerPoint',
    filterMarkdown: 'Fichiers texte (Markdown, TXT, JSON)',
    filterHtml: 'Documents HTML',
    filterWhiteboard: 'Documents de tableau blanc',
    filterVisio: 'Dessins Visio',
    filterPdf: 'Documents PDF',
    errBadArgs: 'Arguments non valides',
    errBadName: 'Nom de fichier non valide',
    errBadExtension: 'Cette extension n’est pas prise en charge et le fichier ne s’ouvrirait plus',
    errMissing: 'Fichier introuvable',
    errExists: 'Un fichier du même nom existe déjà',
    errRenameFailed: 'Échec du renommage',
    errPdfSaveAsFailed: 'Impossible d’enregistrer la copie du PDF',
    errNewTabFailed: 'Impossible de créer le nouveau document',
    errDuplicateFailed: 'Impossible de dupliquer le fichier',
    errUnsupportedExt: 'les fichiers .{ext} ne sont pas pris en charge',
    copySuffix: 'copie',
    menuHelp: 'Aide',
    menuUserGuide: "Guide de l'utilisateur",
    thirdPartyNotices: 'Mentions relatives aux logiciels tiers',
    menuExportDocx: 'Exporter en Word…',
    btnCancel: 'Annuler',
    pdfDocxFailedMsg: "Échec de l'export en Word",
    pdfConvertFailedMsg: "Échec de l'export en Markdown / HTML",
    pdfDocxBusyMsg: "Un export en Word est déjà en cours. Veuillez attendre qu'il se termine.",
    menuExportPptx: 'Exporter en PowerPoint…',
    pdfPptxFailedMsg: "Échec de l'exportation en PowerPoint",
    pdfPptxBusyMsg: "Une exportation est déjà en cours. Veuillez attendre qu'elle se termine.",
    pdfPptxLocalScannedDetail:
      "Chaque page a été exportée sous forme d'image ; le texte des diapositives n'est pas modifiable.",
    menuExportXlsx: 'Exporter en Excel…',
    pdfXlsxFailedMsg: "Échec de l'exportation en Excel",
    pdfXlsxBusyMsg: "Une exportation est déjà en cours. Veuillez attendre qu'elle se termine.",
    pdfXlsxLocalScannedDetail:
      "Les pages numérisées ne peuvent pas être converties en cellules ; la feuille de chaque page contient une ligne d'avertissement.",
    pdfXlsxLocalSkippedMsg: "Certaines pages n'ont pas été converties en cellules",
    pdfXlsxLocalSkippedDetail:
      "Les pages {pages} n'ont pas pu être converties en cellules ; leurs feuilles contiennent une ligne d'avertissement.",
    pdfDocxLocalScannedMsg: 'Document numérisé détecté',
    pdfMdLocalMissingMsg: 'Une partie du contenu manque dans le Markdown',
    pdfMdLocalScannedDetail:
      "Aucun texte modifiable n'a pu être reconnu ; le fichier Markdown ne contient aucun contenu exploitable.",
    pdfMdLocalDroppedDetail:
      "La ou les pages {pages} n'ont pas pu être reconstruites de façon fiable ; le Markdown ne peut pas contenir d'images, leur contenu est donc absent.",
    pdfDocxLocalScannedDetail:
      "Les pages ont été exportées sous forme d'images pour préserver leur apparence ; aucun texte modifiable n'a pu être reconnu.",
    pdfDocxLocalDegradedMsg: 'Certaines pages ont été exportées en images',
    pdfDocxLocalDegradedDetail:
      "Les pages {pages} n'ont pas pu être reconstruites de manière fiable et ont été exportées en images pleine page.",
    pdfDocxLocalOcrMsg: 'Pages numérisées converties en texte modifiable',
    pdfDocxLocalOcrDetail:
      'Les pages {pages} étaient des numérisations ; leur texte a été restitué par OCR local. Veuillez relire le résultat.',
    pdfDocxLocalEncryptedDetail:
      "Ce PDF est chiffré et n'a pas pu être ouvert sans le mot de passe correct.",
    pdfDocxLocalUnsupportedEncDetail:
      'Ce PDF utilise un chiffrement par certificat ou un chiffrement non pris en charge et ne peut pas être converti.',
    pdfPwdTitle: 'Saisir le mot de passe',
    pdfPwdPrompt: "Ce PDF est chiffré. Saisissez le mot de passe pour l'ouvrir.",
    pdfPwdRetryPrompt: 'Mot de passe incorrect. Veuillez réessayer.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Vérification du mot de passe…',
    pdfPwdLabel: 'Mot de passe',
    pdfPwdPlaceholder: 'Saisissez le mot de passe d’ouverture',
    pdfPwdShow: 'Afficher le mot de passe',
    pdfPwdHide: 'Masquer le mot de passe',
    pdfDocxLocalCorruptDetail:
      "Le fichier est endommagé ou n'est pas un PDF valide et ne peut pas être converti.",
    dlgPickSaveDir: "Choisir l'emplacement d'enregistrement par défaut",
    errSaveDirUnusable:
      "Le dossier sélectionné n'est pas accessible en écriture et ne peut pas servir d'emplacement d'enregistrement par défaut",
  },
  de: {
    menuTabSave: 'Speichern',
    menuTabVersions: 'Versionenverlauf',
    menuTabSaveAs: 'Speichern unter…',
    menuTabPrint: 'Drucken…',
    menuTabRename: 'Umbenennen',
    menuTabDuplicate: 'Duplizieren (gespeicherte Datei kopieren)',
    menuTabSplitBeside: 'Nebeneinander teilen',
    menuTabCopyPath: 'Pfad kopieren',
    menuTabCopyName: 'Dateinamen kopieren',
    menuTabReveal: 'Im Ordner anzeigen',
    menuTabOpenDefault: 'Mit Standard-App öffnen',
    menuTabMoveLeft: 'Nach links verschieben',
    menuTabMoveRight: 'Nach rechts verschieben',
    menuTabCloseOthers: 'Andere Tabs schließen',
    menuTabCloseRight: 'Rechts liegende Tabs schließen',
    menuTabCloseAll: 'Alle Tabs schließen',
    menuTabReopen: 'Geschlossenen Tab wieder öffnen',
    menuTabsNotShown: 'Nicht angezeigte Tabs',
    menuTabPin: 'Tab anheften (geladen lassen)',
    menuTabUnpin: 'Tab lösen',
    dlgAddFolderRoot: 'Ordner zur Startseite hinzufügen',
    watchdogTitle: 'Dokument beansprucht zu viele Ressourcen',
    watchdogBody:
      '„{title}“ belegt seit mehreren Minuten viel Arbeitsspeicher oder CPU ({memory} MB, {cpu} % CPU). Sie können weiter warten oder das Dokument schließen (bei ungespeicherten Änderungen werden Sie zuerst zum Speichern gefragt). Diagnosedaten wurden aufgezeichnet.',
    watchdogWait: 'Weiter warten',
    watchdogClose: 'Dokument schließen',
    watchdogIgnore: 'Nicht mehr erinnern',
    watchdogSharedTitle: 'Dokumente beanspruchen zu viele Ressourcen',
    watchdogSharedBody:
      '{count} geöffnete Dokumente teilen sich einen Renderer, der seit mehreren Minuten viel Arbeitsspeicher oder CPU belegt ({memory} MB, {cpu} % CPU insgesamt). Sie können weiter warten oder eines davon schließen (bei ungespeicherten Änderungen werden Sie zuerst zum Speichern gefragt). Diagnosedaten wurden aufgezeichnet.',
    watchdogCloseNamed: '„{title}“ schließen',
    rendererGoneTitle: 'Ein Dokument wurde unerwartet beendet',
    rendererGoneBody:
      '„{title}“ wurde unerwartet geschlossen ({reason}). Ein sehr großes Dokument kann mehr Speicher brauchen, als dieser Computer frei hat. Öffnen Sie es erneut oder schließen Sie es. Diagnosedaten wurden gespeichert.',
    rendererGoneTaskLimit:
      '„{title}“ wurde unerwartet geschlossen ({reason}). Das System hat GenOffice keine neuen Threads mehr starten lassen, weil das Limit von {limit} Tasks erreicht war. Dieses Limit wird vom System oder von dem Programm gesetzt, das GenOffice gestartet hat (cgroup pids.max / systemd TasksMax); dem Computer fehlt kein Speicher. Erneutes Öffnen schlägt wieder fehl, bis das Limit angehoben wird oder andere Dokumente geschlossen werden. Diagnosedaten wurden gespeichert.',
    rendererGoneReopen: 'Erneut öffnen',
    errFolderRootUnusable: 'Der ausgewählte Ordner kann nicht gelesen werden',
    menuFile: 'Datei',
    menuSectionNew: 'Neu',
    menuOpenInNewWindow: 'In neuem Fenster öffnen',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Unbenannte Tabelle',
    untitledDoc: 'Unbenanntes Dokument',
    untitledDeck: 'Unbenannte Präsentation',
    untitledMarkdown: 'Unbenanntes Markdown',
    untitledHtml: 'Unbenanntes HTML',
    untitledWhiteboard: 'Unbenanntes Whiteboard',
    untitledPdf: 'Unbenanntes PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Als PDF exportieren…',
    menuExportImages: 'Als Bilder exportieren…',
    menuExportHtml: 'Als Einzeldatei-HTML exportieren…',
    menuOpenInDocs: 'In Docs umwandeln und öffnen',
    menuPrint: 'Drucken…',
    menuOpen: 'Öffnen…',
    menuSave: 'Speichern',
    menuSaveAs: 'Speichern unter…',
    menuClose: 'Schließen',
    menuEdit: 'Bearbeiten',
    menuView: 'Ansicht',
    menuUiZoomIn: 'Oberfläche vergrößern',
    menuUiZoomOut: 'Oberfläche verkleinern',
    menuUiZoomReset: 'Zoom der Oberfläche auf 100% zurücksetzen',
    menuWindow: 'Fenster',
    menuHome: 'Startseite',
    backToHome: 'Zurück zur Startseite',
    dlgOpenTitle: 'Datei öffnen',
    filterSupported: 'Unterstützte Dateien',
    filterWord: 'Word-Dokumente',
    filterExcel: 'Excel-Arbeitsmappen',
    filterPpt: 'PowerPoint-Präsentationen',
    filterMarkdown: 'Textdateien (Markdown, TXT, JSON)',
    filterHtml: 'HTML-Dokumente',
    filterWhiteboard: 'Whiteboard-Dokumente',
    filterVisio: 'Visio-Zeichnungen',
    filterPdf: 'PDF-Dokumente',
    errBadArgs: 'Ungültige Argumente',
    errBadName: 'Ungültiger Dateiname',
    errBadExtension:
      'Diese Erweiterung wird nicht unterstützt, die Datei ließe sich nicht mehr öffnen',
    errMissing: 'Datei nicht gefunden',
    errExists: 'Eine Datei mit diesem Namen existiert bereits',
    errRenameFailed: 'Umbenennen fehlgeschlagen',
    errPdfSaveAsFailed: 'Die PDF-Kopie konnte nicht gespeichert werden',
    errNewTabFailed: 'Neues Dokument konnte nicht erstellt werden',
    errDuplicateFailed: 'Datei konnte nicht dupliziert werden',
    errUnsupportedExt: '.{ext}-Dateien werden nicht unterstützt',
    copySuffix: 'Kopie',
    menuHelp: 'Hilfe',
    menuUserGuide: 'Benutzerhandbuch',
    thirdPartyNotices: 'Hinweise zu Drittanbietersoftware',
    menuExportDocx: 'Als Word exportieren…',
    btnCancel: 'Abbrechen',
    pdfDocxFailedMsg: 'Word-Export fehlgeschlagen',
    pdfConvertFailedMsg: 'Markdown / HTML-Export fehlgeschlagen',
    pdfDocxBusyMsg: 'Ein Word-Export läuft bereits. Bitte warten Sie, bis er abgeschlossen ist.',
    menuExportPptx: 'Als PowerPoint exportieren…',
    pdfPptxFailedMsg: 'Export als PowerPoint fehlgeschlagen',
    pdfPptxBusyMsg: 'Ein Export läuft bereits. Bitte warten Sie, bis er abgeschlossen ist.',
    pdfPptxLocalScannedDetail:
      'Jede Seite wurde als Bild exportiert; der Text auf den Folien ist nicht bearbeitbar.',
    menuExportXlsx: 'Als Excel exportieren…',
    pdfXlsxFailedMsg: 'Export als Excel fehlgeschlagen',
    pdfXlsxBusyMsg: 'Ein Export läuft bereits. Bitte warten Sie, bis er abgeschlossen ist.',
    pdfXlsxLocalScannedDetail:
      'Gescannte Seiten können nicht in Zellen umgewandelt werden; das Arbeitsblatt jeder Seite enthält stattdessen eine Hinweiszeile.',
    pdfXlsxLocalSkippedMsg: 'Einige Seiten wurden nicht in Zellen umgewandelt',
    pdfXlsxLocalSkippedDetail:
      'Die Seiten {pages} konnten nicht in Zellen umgewandelt werden; ihre Arbeitsblätter enthalten stattdessen eine Hinweiszeile.',
    pdfDocxLocalScannedMsg: 'Gescanntes Dokument erkannt',
    pdfMdLocalMissingMsg: 'Im Markdown fehlt ein Teil des Inhalts',
    pdfMdLocalScannedDetail:
      'Es konnte kein bearbeitbarer Text erkannt werden, die Markdown-Datei enthält keinen verwertbaren Inhalt.',
    pdfMdLocalDroppedDetail:
      'Seite(n) {pages} konnten nicht zuverlässig rekonstruiert werden; Markdown kann keine Bilder enthalten, daher fehlt ihr Inhalt.',
    pdfDocxLocalScannedDetail:
      'Die Seiten wurden als Bilder exportiert, um ihr Aussehen zu erhalten. Es konnte kein bearbeitbarer Text erkannt werden.',
    pdfDocxLocalDegradedMsg: 'Einige Seiten wurden als Bilder exportiert',
    pdfDocxLocalDegradedDetail:
      'Seite(n) {pages} konnten nicht zuverlässig rekonstruiert werden und wurden als ganzseitige Bilder exportiert.',
    pdfDocxLocalOcrMsg: 'Gescannte Seiten in bearbeitbaren Text umgewandelt',
    pdfDocxLocalOcrDetail:
      'Seite(n) {pages} waren Scans; der Text wurde per lokaler OCR wiederhergestellt. Bitte prüfen Sie das Ergebnis.',
    pdfDocxLocalEncryptedDetail:
      'Diese PDF ist verschlüsselt und konnte ohne das richtige Passwort nicht geöffnet werden.',
    pdfDocxLocalUnsupportedEncDetail:
      'Diese PDF verwendet eine zertifikatsbasierte oder nicht unterstützte Verschlüsselung und kann nicht konvertiert werden.',
    pdfPwdTitle: 'Passwort eingeben',
    pdfPwdPrompt: 'Diese PDF ist verschlüsselt. Geben Sie das Passwort zum Öffnen ein.',
    pdfPwdRetryPrompt: 'Falsches Passwort. Bitte versuchen Sie es erneut.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Passwort wird überprüft…',
    pdfPwdLabel: 'Passwort',
    pdfPwdPlaceholder: 'Passwort zum Öffnen eingeben',
    pdfPwdShow: 'Passwort anzeigen',
    pdfPwdHide: 'Passwort ausblenden',
    pdfDocxLocalCorruptDetail:
      'Die Datei ist beschädigt oder keine gültige PDF und kann nicht konvertiert werden.',
    dlgPickSaveDir: 'Standard-Speicherort auswählen',
    errSaveDirUnusable:
      'Der ausgewählte Ordner ist nicht beschreibbar und kann nicht als Standard-Speicherort verwendet werden',
  },
  es: {
    menuTabSave: 'Guardar',
    menuTabVersions: 'Historial de versiones',
    menuTabSaveAs: 'Guardar como…',
    menuTabPrint: 'Imprimir…',
    menuTabRename: 'Cambiar nombre',
    menuTabDuplicate: 'Duplicar (copiar archivo guardado)',
    menuTabSplitBeside: 'Dividir en paralelo',
    menuTabCopyPath: 'Copiar ruta',
    menuTabCopyName: 'Copiar nombre de archivo',
    menuTabReveal: 'Mostrar en la carpeta',
    menuTabOpenDefault: 'Abrir con la aplicación predeterminada',
    menuTabMoveLeft: 'Mover a la izquierda',
    menuTabMoveRight: 'Mover a la derecha',
    menuTabCloseOthers: 'Cerrar las demás pestañas',
    menuTabCloseRight: 'Cerrar pestañas a la derecha',
    menuTabCloseAll: 'Cerrar todas las pestañas',
    menuTabReopen: 'Reabrir pestaña cerrada',
    menuTabsNotShown: 'Pestañas sin mostrar',
    menuTabPin: 'Fijar pestaña (mantener cargada)',
    menuTabUnpin: 'Desfijar pestaña',
    dlgAddFolderRoot: 'Añadir carpeta al inicio',
    watchdogTitle: 'El documento consume demasiados recursos',
    watchdogBody:
      '«{title}» lleva varios minutos usando mucha memoria o CPU ({memory} MB, {cpu} % de CPU). Puedes seguir esperando o cerrar el documento (antes se te pedirá guardar los cambios sin guardar). Se ha registrado el diagnóstico.',
    watchdogWait: 'Seguir esperando',
    watchdogClose: 'Cerrar documento',
    watchdogIgnore: 'No recordar de nuevo',
    watchdogSharedTitle: 'Los documentos consumen demasiados recursos',
    watchdogSharedBody:
      '{count} documentos abiertos comparten un mismo renderizador, que lleva varios minutos usando mucha memoria o CPU ({memory} MB, {cpu} % de CPU en total). Puedes seguir esperando o cerrar cualquiera de ellos (antes se te pedirá guardar los cambios sin guardar). Se ha registrado el diagnóstico.',
    watchdogCloseNamed: 'Cerrar «{title}»',
    rendererGoneTitle: 'Un documento se detuvo inesperadamente',
    rendererGoneBody:
      '«{title}» se cerró inesperadamente ({reason}). Un documento muy grande puede necesitar más memoria de la que este equipo tiene libre. Vuelve a abrirlo para intentarlo de nuevo o ciérralo. Se registraron los diagnósticos.',
    rendererGoneTaskLimit:
      '«{title}» se cerró inesperadamente ({reason}). El sistema se negó a iniciar nuevos hilos para GenOffice porque se alcanzó el límite de {limit} tareas. Este límite lo fija el sistema o el programa que inició GenOffice (cgroup pids.max / systemd TasksMax); al equipo no le falta memoria. Volver a abrirlo fallará de nuevo hasta que se suba el límite o se cierren otros documentos. Se registraron los diagnósticos.',
    rendererGoneReopen: 'Volver a abrir',
    errFolderRootUnusable: 'No se puede leer la carpeta seleccionada',
    menuFile: 'Archivo',
    menuSectionNew: 'Nuevo',
    menuOpenInNewWindow: 'Abrir en una ventana nueva',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Hoja de cálculo sin título',
    untitledDoc: 'Documento sin título',
    untitledDeck: 'Presentación sin título',
    untitledMarkdown: 'Markdown sin título',
    untitledHtml: 'HTML sin título',
    untitledWhiteboard: 'Pizarra sin título',
    untitledPdf: 'PDF sin título',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Exportar como PDF…',
    menuExportImages: 'Exportar como imágenes…',
    menuExportHtml: 'Exportar como HTML de archivo único…',
    menuOpenInDocs: 'Convertir y abrir en Docs',
    menuPrint: 'Imprimir…',
    menuOpen: 'Abrir…',
    menuSave: 'Guardar',
    menuSaveAs: 'Guardar como…',
    menuClose: 'Cerrar',
    menuEdit: 'Edición',
    menuView: 'Ver',
    menuUiZoomIn: 'Agrandar la interfaz',
    menuUiZoomOut: 'Reducir la interfaz',
    menuUiZoomReset: 'Restablecer el zoom de la interfaz al 100%',
    menuWindow: 'Ventana',
    menuHome: 'Inicio',
    backToHome: 'Volver al inicio',
    dlgOpenTitle: 'Abrir archivo',
    filterSupported: 'Archivos compatibles',
    filterWord: 'Documentos de Word',
    filterExcel: 'Libros de Excel',
    filterPpt: 'Presentaciones de PowerPoint',
    filterMarkdown: 'Archivos de texto (Markdown, TXT, JSON)',
    filterHtml: 'Documentos HTML',
    filterWhiteboard: 'Documentos de pizarra',
    filterVisio: 'Dibujos de Visio',
    filterPdf: 'Documentos PDF',
    errBadArgs: 'Argumentos no válidos',
    errBadName: 'Nombre de archivo no válido',
    errBadExtension: 'Esa extensión no es compatible y el archivo dejaría de abrirse',
    errMissing: 'Archivo no encontrado',
    errExists: 'Ya existe un archivo con ese nombre',
    errRenameFailed: 'No se pudo cambiar el nombre',
    errPdfSaveAsFailed: 'No se pudo guardar la copia del PDF',
    errNewTabFailed: 'No se pudo crear el nuevo documento',
    errDuplicateFailed: 'No se pudo duplicar el archivo',
    errUnsupportedExt: 'los archivos .{ext} no son compatibles',
    copySuffix: 'copia',
    menuHelp: 'Ayuda',
    menuUserGuide: 'Guía del usuario',
    thirdPartyNotices: 'Avisos de software de terceros',
    menuExportDocx: 'Exportar como Word…',
    btnCancel: 'Cancelar',
    pdfDocxFailedMsg: 'Error al exportar como Word',
    pdfConvertFailedMsg: 'Error al exportar como Markdown / HTML',
    pdfDocxBusyMsg: 'Ya hay una exportación a Word en curso. Espera a que termine.',
    menuExportPptx: 'Exportar como PowerPoint…',
    pdfPptxFailedMsg: 'Error al exportar como PowerPoint',
    pdfPptxBusyMsg: 'Ya hay una exportación en curso. Espere a que termine.',
    pdfPptxLocalScannedDetail:
      'Cada página se exportó como imagen; el texto de las diapositivas no es editable.',
    menuExportXlsx: 'Exportar como Excel…',
    pdfXlsxFailedMsg: 'Error al exportar como Excel',
    pdfXlsxBusyMsg: 'Ya hay una exportación en curso. Espere a que termine.',
    pdfXlsxLocalScannedDetail:
      'Las páginas escaneadas no se pueden convertir en celdas; la hoja de cada página incluye una fila de aviso.',
    pdfXlsxLocalSkippedMsg: 'Algunas páginas no se convirtieron en celdas',
    pdfXlsxLocalSkippedDetail:
      'Las páginas {pages} no se pudieron convertir en celdas; sus hojas incluyen una fila de aviso.',
    pdfDocxLocalScannedMsg: 'Documento escaneado detectado',
    pdfMdLocalMissingMsg: 'Falta parte del contenido en el Markdown',
    pdfMdLocalScannedDetail:
      'No se pudo reconocer texto editable, por lo que el archivo Markdown no tiene contenido utilizable.',
    pdfMdLocalDroppedDetail:
      'La(s) página(s) {pages} no se pudieron reconstruir de forma fiable; Markdown no admite imágenes, así que su contenido falta.',
    pdfDocxLocalScannedDetail:
      'Las páginas se exportaron como imágenes para conservar su aspecto. No se pudo reconocer texto editable.',
    pdfDocxLocalDegradedMsg: 'Algunas páginas se exportaron como imágenes',
    pdfDocxLocalDegradedDetail:
      'Las páginas {pages} no se pudieron reconstruir de forma fiable y se exportaron como imágenes de página completa.',
    pdfDocxLocalOcrMsg: 'Páginas escaneadas convertidas en texto editable',
    pdfDocxLocalOcrDetail:
      'Las páginas {pages} eran escaneos; su texto se recuperó con OCR local. Revise el resultado.',
    pdfDocxLocalEncryptedDetail:
      'Este PDF está cifrado y no se pudo abrir sin la contraseña correcta.',
    pdfDocxLocalUnsupportedEncDetail:
      'Este PDF usa cifrado basado en certificados u otro cifrado no compatible y no se puede convertir.',
    pdfPwdTitle: 'Introducir contraseña',
    pdfPwdPrompt: 'Este PDF está cifrado. Introduzca la contraseña para abrirlo.',
    pdfPwdRetryPrompt: 'Contraseña incorrecta. Inténtelo de nuevo.',
    pdfPwdOk: 'Aceptar',
    pdfPwdVerifying: 'Verificando la contraseña…',
    pdfPwdLabel: 'Contraseña',
    pdfPwdPlaceholder: 'Escriba la contraseña de apertura',
    pdfPwdShow: 'Mostrar contraseña',
    pdfPwdHide: 'Ocultar contraseña',
    pdfDocxLocalCorruptDetail:
      'El archivo está dañado o no es un PDF válido y no se puede convertir.',
    dlgPickSaveDir: 'Elegir ubicación de guardado predeterminada',
    errSaveDirUnusable:
      'La carpeta seleccionada no admite escritura y no puede usarse como ubicación de guardado predeterminada',
  },
  th: {
    menuTabSave: 'บันทึก',
    menuTabVersions: 'ประวัติเวอร์ชัน',
    menuTabSaveAs: 'บันทึกเป็น…',
    menuTabPrint: 'พิมพ์…',
    menuTabRename: 'เปลี่ยนชื่อ',
    menuTabDuplicate: 'ทำสำเนา (คัดลอกไฟล์ที่บันทึกไว้)',
    menuTabSplitBeside: 'แบ่งหน้าต่างเคียงข้างกัน',
    menuTabCopyPath: 'คัดลอกเส้นทาง',
    menuTabCopyName: 'คัดลอกชื่อไฟล์',
    menuTabReveal: 'แสดงในโฟลเดอร์',
    menuTabOpenDefault: 'เปิดด้วยแอปเริ่มต้น',
    menuTabMoveLeft: 'ย้ายไปทางซ้าย',
    menuTabMoveRight: 'ย้ายไปทางขวา',
    menuTabCloseOthers: 'ปิดแท็บอื่น',
    menuTabCloseRight: 'ปิดแท็บทางขวา',
    menuTabCloseAll: 'ปิดแท็บทั้งหมด',
    menuTabReopen: 'เปิดแท็บที่ปิดไปอีกครั้ง',
    menuTabsNotShown: 'แท็บที่ไม่แสดง',
    menuTabPin: 'ปักหมุดแท็บ (ไม่พักการทำงาน)',
    menuTabUnpin: 'เลิกปักหมุดแท็บ',
    dlgAddFolderRoot: 'เพิ่มโฟลเดอร์ไปยังหน้าแรก',
    watchdogTitle: 'เอกสารใช้ทรัพยากรมากเกินไป',
    watchdogBody:
      '"{title}" ใช้หน่วยความจำหรือ CPU จำนวนมากติดต่อกันหลายนาที (หน่วยความจำ {memory} MB, CPU {cpu}%) คุณสามารถรอต่อไปหรือปิดเอกสารนี้ได้ (หากมีการเปลี่ยนแปลงที่ยังไม่บันทึกจะถามให้บันทึกก่อน) บันทึกข้อมูลวินิจฉัยแล้ว',
    watchdogWait: 'รอต่อไป',
    watchdogClose: 'ปิดเอกสาร',
    watchdogIgnore: 'ไม่ต้องเตือนอีก',
    watchdogSharedTitle: 'เอกสารหลายฉบับใช้ทรัพยากรมากเกินไป',
    watchdogSharedBody:
      'เอกสาร {count} ฉบับที่เปิดอยู่ใช้ตัวเรนเดอร์เดียวกัน ซึ่งใช้หน่วยความจำหรือ CPU จำนวนมากติดต่อกันหลายนาที (รวมหน่วยความจำ {memory} MB, CPU {cpu}%) คุณสามารถรอต่อไปหรือปิดฉบับใดฉบับหนึ่งได้ (หากมีการเปลี่ยนแปลงที่ยังไม่บันทึกจะถามให้บันทึกก่อน) บันทึกข้อมูลวินิจฉัยแล้ว',
    watchdogCloseNamed: 'ปิด "{title}"',
    rendererGoneTitle: 'เอกสารหยุดทำงานโดยไม่คาดคิด',
    rendererGoneBody:
      '“{title}” ปิดลงโดยไม่คาดคิด ({reason}) เอกสารที่ใหญ่มากอาจต้องใช้หน่วยความจำมากกว่าที่คอมพิวเตอร์เครื่องนี้มีว่าง เปิดใหม่เพื่อลองอีกครั้ง หรือปิดเอกสาร บันทึกข้อมูลวินิจฉัยไว้แล้ว',
    rendererGoneTaskLimit:
      '“{title}” ปิดลงโดยไม่คาดคิด ({reason}) ระบบปฏิเสธการเริ่มเธรดใหม่ให้ GenOffice เพราะถึงขีดจำกัดจำนวนงาน {limit} แล้ว ขีดจำกัดนี้กำหนดโดยระบบหรือโปรแกรมที่เปิด GenOffice (cgroup pids.max / systemd TasksMax) ไม่ใช่เพราะหน่วยความจำไม่พอ การเปิดใหม่จะล้มเหลวอีกจนกว่าจะเพิ่มขีดจำกัดหรือปิดเอกสารอื่น บันทึกข้อมูลวินิจฉัยไว้แล้ว',
    rendererGoneReopen: 'เปิดใหม่',
    errFolderRootUnusable: 'ไม่สามารถอ่านโฟลเดอร์ที่เลือกได้',
    menuFile: 'ไฟล์',
    menuSectionNew: 'สร้างใหม่',
    menuOpenInNewWindow: 'เปิดในหน้าต่างใหม่',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'สเปรดชีตไม่มีชื่อ',
    untitledDoc: 'เอกสารไม่มีชื่อ',
    untitledDeck: 'งานนำเสนอไม่มีชื่อ',
    untitledMarkdown: 'Markdown ไม่มีชื่อ',
    untitledHtml: 'HTML ไม่มีชื่อ',
    untitledWhiteboard: 'ไวท์บอร์ดไม่มีชื่อ',
    untitledPdf: 'PDF ไม่มีชื่อ',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'ส่งออกเป็น PDF…',
    menuExportImages: 'ส่งออกเป็นรูปภาพ…',
    menuExportHtml: 'ส่งออกเป็น HTML ไฟล์เดียว…',
    menuOpenInDocs: 'แปลงและเปิดใน Docs',
    menuPrint: 'พิมพ์…',
    menuOpen: 'เปิด…',
    menuSave: 'บันทึก',
    menuSaveAs: 'บันทึกเป็น…',
    menuClose: 'ปิด',
    menuEdit: 'แก้ไข',
    menuView: 'มุมมอง',
    menuUiZoomIn: 'ขยายส่วนติดต่อผู้ใช้',
    menuUiZoomOut: 'ย่อส่วนติดต่อผู้ใช้',
    menuUiZoomReset: 'รีเซ็ตสเกลส่วนติดต่อผู้ใช้เป็น 100%',
    menuWindow: 'หน้าต่าง',
    menuHome: 'หน้าแรก',
    backToHome: 'กลับไปหน้าแรก',
    dlgOpenTitle: 'เปิดไฟล์',
    filterSupported: 'ไฟล์ที่รองรับ',
    filterWord: 'เอกสาร Word',
    filterExcel: 'เวิร์กบุ๊ก Excel',
    filterPpt: 'งานนำเสนอ PowerPoint',
    filterMarkdown: 'ไฟล์ข้อความ (Markdown, TXT, JSON)',
    filterHtml: 'เอกสาร HTML',
    filterWhiteboard: 'เอกสารไวท์บอร์ด',
    filterVisio: 'ภาพวาด Visio',
    filterPdf: 'เอกสาร PDF',
    errBadArgs: 'อาร์กิวเมนต์ไม่ถูกต้อง',
    errBadName: 'ชื่อไฟล์ไม่ถูกต้อง',
    errBadExtension: 'ไม่รองรับส่วนขยายนี้ ไฟล์จะเปิดไม่ได้',
    errMissing: 'ไม่พบไฟล์',
    errExists: 'มีไฟล์ชื่อเดียวกันอยู่แล้ว',
    errRenameFailed: 'เปลี่ยนชื่อไม่สำเร็จ',
    errPdfSaveAsFailed: 'บันทึกสำเนา PDF ไม่สำเร็จ',
    errNewTabFailed: 'สร้างเอกสารใหม่ไม่สำเร็จ',
    errDuplicateFailed: 'ไม่สามารถทำสำเนาไฟล์ได้',
    errUnsupportedExt: 'ไม่รองรับไฟล์ .{ext}',
    copySuffix: 'สำเนา',
    menuHelp: 'วิธีใช้',
    menuUserGuide: 'คู่มือผู้ใช้',
    thirdPartyNotices: 'ประกาศเกี่ยวกับซอฟต์แวร์ของบุคคลที่สาม',
    menuExportDocx: 'ส่งออกเป็น Word…',
    btnCancel: 'ยกเลิก',
    pdfDocxFailedMsg: 'ส่งออกเป็น Word ไม่สำเร็จ',
    pdfConvertFailedMsg: 'ส่งออกเป็น Markdown / HTML ไม่สำเร็จ',
    pdfDocxBusyMsg: 'กำลังส่งออกเป็น Word อยู่ โปรดรอให้เสร็จสิ้นก่อน',
    menuExportPptx: 'ส่งออกเป็น PowerPoint…',
    pdfPptxFailedMsg: 'การส่งออกเป็น PowerPoint ล้มเหลว',
    pdfPptxBusyMsg: 'กำลังแปลงอยู่ โปรดรอให้การส่งออกปัจจุบันเสร็จสิ้น',
    pdfPptxLocalScannedDetail: 'แต่ละหน้าถูกส่งออกเป็นรูปภาพ ข้อความในสไลด์จึงแก้ไขไม่ได้',
    menuExportXlsx: 'ส่งออกเป็น Excel…',
    pdfXlsxFailedMsg: 'การส่งออกเป็น Excel ล้มเหลว',
    pdfXlsxBusyMsg: 'กำลังแปลงอยู่ โปรดรอให้การส่งออกปัจจุบันเสร็จสิ้น',
    pdfXlsxLocalScannedDetail:
      'หน้าที่สแกนไม่สามารถแปลงเป็นเซลล์ได้ เวิร์กชีตของแต่ละหน้าจึงมีแถวแจ้งเตือนแทน',
    pdfXlsxLocalSkippedMsg: 'บางหน้าไม่ได้ถูกแปลงเป็นเซลล์',
    pdfXlsxLocalSkippedDetail:
      'หน้า {pages} ไม่สามารถแปลงเป็นเซลล์ได้ เวิร์กชีตของหน้าดังกล่าวมีแถวแจ้งเตือนแทน',
    pdfDocxLocalScannedMsg: 'ตรวจพบเอกสารสแกน',
    pdfMdLocalMissingMsg: 'เนื้อหาบางส่วนหายไปจาก Markdown',
    pdfMdLocalScannedDetail:
      'ไม่สามารถรู้จำข้อความที่แก้ไขได้ ไฟล์ Markdown จึงไม่มีเนื้อหาที่ใช้งานได้',
    pdfMdLocalDroppedDetail:
      'หน้า {pages} ไม่สามารถสร้างเค้าโครงใหม่ได้อย่างน่าเชื่อถือ Markdown ไม่รองรับรูปภาพ เนื้อหาของหน้าเหล่านี้จึงหายไป',
    pdfDocxLocalScannedDetail:
      'ส่งออกแต่ละหน้าเป็นรูปภาพเพื่อคงรูปลักษณ์เดิม ไม่สามารถจดจำข้อความที่แก้ไขได้',
    pdfDocxLocalDegradedMsg: 'บางหน้าถูกส่งออกเป็นรูปภาพ',
    pdfDocxLocalDegradedDetail:
      'หน้า {pages} ไม่สามารถสร้างเลย์เอาต์ใหม่ได้อย่างน่าเชื่อถือ จึงส่งออกเป็นรูปภาพทั้งหน้า',
    pdfDocxLocalOcrMsg: 'แปลงหน้าสแกนเป็นข้อความที่แก้ไขได้แล้ว',
    pdfDocxLocalOcrDetail:
      'หน้า {pages} เป็นภาพสแกน ระบบกู้คืนข้อความด้วย OCR ในเครื่องแล้ว โปรดตรวจทานผลลัพธ์',
    pdfDocxLocalEncryptedDetail: 'PDF นี้ถูกเข้ารหัสและไม่สามารถเปิดได้โดยไม่มีรหัสผ่านที่ถูกต้อง',
    pdfDocxLocalUnsupportedEncDetail:
      'PDF นี้ใช้การเข้ารหัสแบบใบรับรองหรือการเข้ารหัสที่ไม่รองรับ จึงไม่สามารถแปลงได้',
    pdfPwdTitle: 'ป้อนรหัสผ่าน',
    pdfPwdPrompt: 'PDF นี้ถูกเข้ารหัส โปรดป้อนรหัสผ่านเพื่อเปิด',
    pdfPwdRetryPrompt: 'รหัสผ่านไม่ถูกต้อง โปรดลองอีกครั้ง',
    pdfPwdOk: 'ตกลง',
    pdfPwdVerifying: 'กำลังตรวจสอบรหัสผ่าน…',
    pdfPwdLabel: 'รหัสผ่าน',
    pdfPwdPlaceholder: 'ป้อนรหัสผ่านเพื่อเปิด',
    pdfPwdShow: 'แสดงรหัสผ่าน',
    pdfPwdHide: 'ซ่อนรหัสผ่าน',
    pdfDocxLocalCorruptDetail: 'ไฟล์เสียหายหรือไม่ใช่ PDF ที่ถูกต้อง จึงไม่สามารถแปลงได้',
    dlgPickSaveDir: 'เลือกตำแหน่งบันทึกเริ่มต้น',
    errSaveDirUnusable: 'โฟลเดอร์ที่เลือกไม่สามารถเขียนได้ จึงใช้เป็นตำแหน่งบันทึกเริ่มต้นไม่ได้',
  },
  id: {
    menuTabSave: 'Simpan',
    menuTabVersions: 'Riwayat Versi',
    menuTabSaveAs: 'Simpan sebagai…',
    menuTabPrint: 'Cetak…',
    menuTabRename: 'Ganti nama',
    menuTabDuplicate: 'Duplikat (salin berkas tersimpan)',
    menuTabSplitBeside: 'Bagi berdampingan',
    menuTabCopyPath: 'Salin lokasi',
    menuTabCopyName: 'Salin nama berkas',
    menuTabReveal: 'Tampilkan di folder',
    menuTabOpenDefault: 'Buka dengan aplikasi default',
    menuTabMoveLeft: 'Pindah ke kiri',
    menuTabMoveRight: 'Pindah ke kanan',
    menuTabCloseOthers: 'Tutup tab lain',
    menuTabCloseRight: 'Tutup tab di kanan',
    menuTabCloseAll: 'Tutup semua tab',
    menuTabReopen: 'Buka kembali tab tertutup',
    menuTabsNotShown: 'Tab yang tidak ditampilkan',
    menuTabPin: 'Sematkan tab (tetap dimuat)',
    menuTabUnpin: 'Lepas sematan tab',
    dlgAddFolderRoot: 'Tambahkan Folder ke Beranda',
    watchdogTitle: 'Dokumen menggunakan terlalu banyak sumber daya',
    watchdogBody:
      '"{title}" telah menggunakan banyak memori atau CPU selama beberapa menit ({memory} MB, CPU {cpu}%). Anda dapat terus menunggu atau menutup dokumen ini (perubahan yang belum disimpan akan ditanyakan lebih dulu). Diagnostik telah dicatat.',
    watchdogWait: 'Terus Menunggu',
    watchdogClose: 'Tutup Dokumen',
    watchdogIgnore: 'Jangan ingatkan lagi',
    watchdogSharedTitle: 'Beberapa dokumen menggunakan terlalu banyak sumber daya',
    watchdogSharedBody:
      '{count} dokumen yang terbuka berbagi satu perender, yang telah menggunakan banyak memori atau CPU selama beberapa menit (total {memory} MB, CPU {cpu}%). Anda dapat terus menunggu atau menutup salah satunya (perubahan yang belum disimpan akan ditanyakan lebih dulu). Diagnostik telah dicatat.',
    watchdogCloseNamed: 'Tutup "{title}"',
    rendererGoneTitle: 'Dokumen berhenti tiba-tiba',
    rendererGoneBody:
      '“{title}” tertutup tiba-tiba ({reason}). Dokumen yang sangat besar bisa membutuhkan memori lebih banyak daripada yang masih kosong di komputer ini. Buka ulang untuk mencoba lagi, atau tutup. Diagnostik sudah dicatat.',
    rendererGoneTaskLimit:
      '“{title}” tertutup tiba-tiba ({reason}). Sistem menolak memulai thread baru untuk GenOffice karena batas {limit} tugas sudah tercapai. Batas ini ditetapkan oleh sistem atau oleh program yang menjalankan GenOffice (cgroup pids.max / systemd TasksMax); komputer tidak kekurangan memori. Membuka ulang akan gagal lagi sampai batas dinaikkan atau dokumen lain ditutup. Diagnostik sudah dicatat.',
    rendererGoneReopen: 'Buka Ulang',
    errFolderRootUnusable: 'Folder yang dipilih tidak dapat dibaca',
    menuFile: 'File',
    menuSectionNew: 'Baru',
    menuOpenInNewWindow: 'Buka di Jendela Baru',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Spreadsheet tanpa judul',
    untitledDoc: 'Dokumen tanpa judul',
    untitledDeck: 'Presentasi tanpa judul',
    untitledMarkdown: 'Markdown tanpa judul',
    untitledHtml: 'HTML tanpa judul',
    untitledWhiteboard: 'Papan tulis tanpa judul',
    untitledPdf: 'PDF tanpa judul',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Ekspor sebagai PDF…',
    menuExportImages: 'Ekspor sebagai gambar…',
    menuExportHtml: 'Ekspor sebagai HTML satu file…',
    menuOpenInDocs: 'Konversi dan buka di Docs',
    menuPrint: 'Cetak…',
    menuOpen: 'Buka…',
    menuSave: 'Simpan',
    menuSaveAs: 'Simpan Sebagai…',
    menuClose: 'Tutup',
    menuEdit: 'Edit',
    menuView: 'Tampilan',
    menuUiZoomIn: 'Perbesar Antarmuka',
    menuUiZoomOut: 'Perkecil Antarmuka',
    menuUiZoomReset: 'Atur Ulang Skala Antarmuka ke 100%',
    menuWindow: 'Jendela',
    menuHome: 'Beranda',
    backToHome: 'Kembali ke Beranda',
    dlgOpenTitle: 'Buka File',
    filterSupported: 'File yang Didukung',
    filterWord: 'Dokumen Word',
    filterExcel: 'Buku Kerja Excel',
    filterPpt: 'Presentasi PowerPoint',
    filterMarkdown: 'File teks (Markdown, TXT, JSON)',
    filterHtml: 'Dokumen HTML',
    filterWhiteboard: 'Dokumen papan tulis',
    filterVisio: 'Gambar Visio',
    filterPdf: 'Dokumen PDF',
    errBadArgs: 'Argumen tidak valid',
    errBadName: 'Nama file tidak valid',
    errBadExtension: 'Ekstensi itu tidak didukung dan berkas tidak akan bisa dibuka',
    errMissing: 'File tidak ditemukan',
    errExists: 'File dengan nama tersebut sudah ada',
    errRenameFailed: 'Gagal mengganti nama',
    errPdfSaveAsFailed: 'Gagal menyimpan salinan PDF',
    errNewTabFailed: 'Gagal membuat dokumen baru',
    errDuplicateFailed: 'Tidak dapat menduplikasi berkas',
    errUnsupportedExt: 'file .{ext} tidak didukung',
    copySuffix: 'salinan',
    menuHelp: 'Bantuan',
    menuUserGuide: 'Panduan Pengguna',
    thirdPartyNotices: 'Pemberitahuan Perangkat Lunak Pihak Ketiga',
    menuExportDocx: 'Ekspor sebagai Word…',
    btnCancel: 'Batal',
    pdfDocxFailedMsg: 'Gagal mengekspor sebagai Word',
    pdfConvertFailedMsg: 'Gagal mengekspor sebagai Markdown / HTML',
    pdfDocxBusyMsg: 'Ekspor ke Word sedang berlangsung. Harap tunggu hingga selesai.',
    menuExportPptx: 'Ekspor sebagai PowerPoint…',
    pdfPptxFailedMsg: 'Gagal mengekspor sebagai PowerPoint',
    pdfPptxBusyMsg: 'Ekspor sedang berlangsung. Harap tunggu hingga selesai.',
    pdfPptxLocalScannedDetail:
      'Setiap halaman diekspor sebagai gambar; teks pada slide tidak dapat diedit.',
    menuExportXlsx: 'Ekspor sebagai Excel…',
    pdfXlsxFailedMsg: 'Gagal mengekspor sebagai Excel',
    pdfXlsxBusyMsg: 'Ekspor sedang berlangsung. Harap tunggu hingga selesai.',
    pdfXlsxLocalScannedDetail:
      'Halaman hasil pindaian tidak dapat diubah menjadi sel; lembar kerja setiap halaman berisi baris pemberitahuan.',
    pdfXlsxLocalSkippedMsg: 'Beberapa halaman tidak diubah menjadi sel',
    pdfXlsxLocalSkippedDetail:
      'Halaman {pages} tidak dapat diubah menjadi sel; lembar kerjanya berisi baris pemberitahuan.',
    pdfDocxLocalScannedMsg: 'Dokumen hasil pindaian terdeteksi',
    pdfMdLocalMissingMsg: 'Sebagian konten hilang dari Markdown',
    pdfMdLocalScannedDetail:
      'Tidak ada teks yang dapat diedit yang dikenali, sehingga file Markdown tidak memiliki konten yang dapat digunakan.',
    pdfMdLocalDroppedDetail:
      'Halaman {pages} tidak dapat direkonstruksi dengan andal; Markdown tidak dapat memuat gambar, sehingga kontennya hilang.',
    pdfDocxLocalScannedDetail:
      'Halaman diekspor sebagai gambar untuk mempertahankan tampilannya. Tidak ada teks yang dapat diedit yang berhasil dikenali.',
    pdfDocxLocalDegradedMsg: 'Beberapa halaman diekspor sebagai gambar',
    pdfDocxLocalDegradedDetail:
      'Halaman {pages} tidak dapat direkonstruksi dengan andal dan diekspor sebagai gambar satu halaman penuh.',
    pdfDocxLocalOcrMsg: 'Halaman pindaian diubah menjadi teks yang dapat diedit',
    pdfDocxLocalOcrDetail:
      'Halaman {pages} adalah hasil pindaian; teksnya dipulihkan dengan OCR lokal. Harap periksa hasilnya.',
    pdfDocxLocalEncryptedDetail:
      'PDF ini terenkripsi dan tidak dapat dibuka tanpa kata sandi yang benar.',
    pdfDocxLocalUnsupportedEncDetail:
      'PDF ini menggunakan enkripsi berbasis sertifikat atau enkripsi yang tidak didukung dan tidak dapat dikonversi.',
    pdfPwdTitle: 'Masukkan Kata Sandi',
    pdfPwdPrompt: 'PDF ini terenkripsi. Masukkan kata sandi untuk membukanya.',
    pdfPwdRetryPrompt: 'Kata sandi salah. Silakan coba lagi.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Memverifikasi kata sandi…',
    pdfPwdLabel: 'Kata sandi',
    pdfPwdPlaceholder: 'Masukkan kata sandi buka',
    pdfPwdShow: 'Tampilkan kata sandi',
    pdfPwdHide: 'Sembunyikan kata sandi',
    pdfDocxLocalCorruptDetail:
      'File rusak atau bukan PDF yang valid sehingga tidak dapat dikonversi.',
    dlgPickSaveDir: 'Pilih Lokasi Penyimpanan Default',
    errSaveDirUnusable:
      'Folder yang dipilih tidak dapat ditulis dan tidak bisa digunakan sebagai lokasi penyimpanan default',
  },
  ru: {
    menuTabSave: 'Сохранить',
    menuTabVersions: 'История версий',
    menuTabSaveAs: 'Сохранить как…',
    menuTabPrint: 'Печать…',
    menuTabRename: 'Переименовать',
    menuTabDuplicate: 'Создать копию (сохранённый файл)',
    menuTabSplitBeside: 'Разделить экран',
    menuTabCopyPath: 'Копировать путь',
    menuTabCopyName: 'Копировать имя файла',
    menuTabReveal: 'Показать в папке',
    menuTabOpenDefault: 'Открыть в приложении по умолчанию',
    menuTabMoveLeft: 'Переместить влево',
    menuTabMoveRight: 'Переместить вправо',
    menuTabCloseOthers: 'Закрыть другие вкладки',
    menuTabCloseRight: 'Закрыть вкладки справа',
    menuTabCloseAll: 'Закрыть все вкладки',
    menuTabReopen: 'Открыть закрытую вкладку',
    menuTabsNotShown: 'Не показанные вкладки',
    menuTabPin: 'Закрепить вкладку (не усыплять)',
    menuTabUnpin: 'Открепить вкладку',
    dlgAddFolderRoot: 'Добавить папку на главную',
    watchdogTitle: 'Документ потребляет слишком много ресурсов',
    watchdogBody:
      '«{title}» уже несколько минут использует много памяти или процессора ({memory} МБ, {cpu}% CPU). Можно подождать ещё или закрыть документ (при несохранённых изменениях сначала будет предложено сохранить). Диагностика записана.',
    watchdogWait: 'Подождать',
    watchdogClose: 'Закрыть документ',
    watchdogIgnore: 'Больше не напоминать',
    watchdogSharedTitle: 'Документы потребляют слишком много ресурсов',
    watchdogSharedBody:
      'Открытые документы ({count}) используют общий процесс рендеринга, который уже несколько минут потребляет много памяти или процессора (всего {memory} МБ, {cpu}% CPU). Можно подождать ещё или закрыть любой из них (при несохранённых изменениях сначала будет предложено сохранить). Диагностика записана.',
    watchdogCloseNamed: 'Закрыть «{title}»',
    rendererGoneTitle: 'Документ неожиданно остановлен',
    rendererGoneBody:
      '«{title}» неожиданно закрылся ({reason}). Очень большому документу может требоваться больше памяти, чем свободно на этом компьютере. Откройте его снова или закройте. Диагностика записана.',
    rendererGoneTaskLimit:
      '«{title}» неожиданно закрылся ({reason}). Система отказалась запускать новые потоки для GenOffice, потому что достигнут лимит в {limit} задач. Этот лимит задан системой или программой, запустившей GenOffice (cgroup pids.max / systemd TasksMax); памяти на компьютере достаточно. Повторное открытие снова завершится ошибкой, пока лимит не будет увеличен или не будут закрыты другие документы. Диагностика записана.',
    rendererGoneReopen: 'Открыть снова',
    errFolderRootUnusable: 'Не удалось прочитать выбранную папку',
    menuFile: 'Файл',
    menuSectionNew: 'Создать',
    menuOpenInNewWindow: 'Открыть в новом окне',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Таблица без названия',
    untitledDoc: 'Документ без названия',
    untitledDeck: 'Презентация без названия',
    untitledMarkdown: 'Markdown без названия',
    untitledHtml: 'HTML без названия',
    untitledWhiteboard: 'Доска без названия',
    untitledPdf: 'PDF без названия',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Экспортировать в PDF…',
    menuExportImages: 'Экспорт в изображения…',
    menuExportHtml: 'Экспортировать в один файл HTML…',
    menuOpenInDocs: 'Преобразовать и открыть в Docs',
    menuPrint: 'Печать…',
    menuOpen: 'Открыть…',
    menuSave: 'Сохранить',
    menuSaveAs: 'Сохранить как…',
    menuClose: 'Закрыть',
    menuEdit: 'Правка',
    menuView: 'Вид',
    menuUiZoomIn: 'Увеличить интерфейс',
    menuUiZoomOut: 'Уменьшить интерфейс',
    menuUiZoomReset: 'Сбросить масштаб интерфейса к 100%',
    menuWindow: 'Окно',
    menuHome: 'Главная',
    backToHome: 'Вернуться на главную',
    dlgOpenTitle: 'Открытие файла',
    filterSupported: 'Поддерживаемые файлы',
    filterWord: 'Документы Word',
    filterExcel: 'Книги Excel',
    filterPpt: 'Презентации PowerPoint',
    filterMarkdown: 'Текстовые файлы (Markdown, TXT, JSON)',
    filterHtml: 'Документы HTML',
    filterWhiteboard: 'Документы доски',
    filterVisio: 'Документы Visio',
    filterPdf: 'Документы PDF',
    errBadArgs: 'Недопустимые аргументы',
    errBadName: 'Недопустимое имя файла',
    errBadExtension: 'Это расширение не поддерживается, и файл больше не откроется',
    errMissing: 'Файл не найден',
    errExists: 'Файл с таким именем уже существует',
    errRenameFailed: 'Не удалось переименовать',
    errPdfSaveAsFailed: 'Не удалось сохранить копию PDF',
    errNewTabFailed: 'Не удалось создать новый документ',
    errDuplicateFailed: 'Не удалось создать копию файла',
    errUnsupportedExt: 'файлы .{ext} не поддерживаются',
    copySuffix: 'копия',
    menuHelp: 'Справка',
    menuUserGuide: 'Руководство пользователя',
    thirdPartyNotices: 'Уведомления о стороннем ПО',
    menuExportDocx: 'Экспортировать в Word…',
    btnCancel: 'Отмена',
    pdfDocxFailedMsg: 'Не удалось экспортировать в Word',
    pdfConvertFailedMsg: 'Не удалось экспортировать в Markdown / HTML',
    pdfDocxBusyMsg: 'Экспорт в Word уже выполняется. Дождитесь его завершения.',
    menuExportPptx: 'Экспортировать в PowerPoint…',
    pdfPptxFailedMsg: 'Не удалось экспортировать в PowerPoint',
    pdfPptxBusyMsg: 'Экспорт уже выполняется. Дождитесь его завершения.',
    pdfPptxLocalScannedDetail:
      'Каждая страница экспортирована как изображение; текст на слайдах нельзя редактировать.',
    menuExportXlsx: 'Экспортировать в Excel…',
    pdfXlsxFailedMsg: 'Не удалось экспортировать в Excel',
    pdfXlsxBusyMsg: 'Экспорт уже выполняется. Дождитесь его завершения.',
    pdfXlsxLocalScannedDetail:
      'Отсканированные страницы нельзя преобразовать в ячейки; на листе каждой страницы добавлена строка с уведомлением.',
    pdfXlsxLocalSkippedMsg: 'Некоторые страницы не были преобразованы в ячейки',
    pdfXlsxLocalSkippedDetail:
      'Страницы {pages} не удалось преобразовать в ячейки; на их листах добавлена строка с уведомлением.',
    pdfDocxLocalScannedMsg: 'Обнаружен отсканированный документ',
    pdfMdLocalMissingMsg: 'В Markdown отсутствует часть содержимого',
    pdfMdLocalScannedDetail:
      'Редактируемый текст распознать не удалось, поэтому файл Markdown не содержит полезного содержимого.',
    pdfMdLocalDroppedDetail:
      'Страницы {pages} не удалось надёжно восстановить; Markdown не может содержать изображения, поэтому их содержимое отсутствует.',
    pdfDocxLocalScannedDetail:
      'Страницы экспортированы как изображения, чтобы сохранить их вид. Редактируемый текст распознать не удалось.',
    pdfDocxLocalDegradedMsg: 'Некоторые страницы экспортированы как изображения',
    pdfDocxLocalDegradedDetail:
      'Страницы {pages} не удалось надёжно реконструировать; они экспортированы как полностраничные изображения.',
    pdfDocxLocalOcrMsg: 'Отсканированные страницы преобразованы в редактируемый текст',
    pdfDocxLocalOcrDetail:
      'Страницы {pages} были сканами; текст восстановлен локальным OCR. Проверьте результат.',
    pdfDocxLocalEncryptedDetail:
      'Этот PDF зашифрован, и его не удалось открыть без правильного пароля.',
    pdfDocxLocalUnsupportedEncDetail:
      'Этот PDF использует шифрование на основе сертификата или другое неподдерживаемое шифрование и не может быть преобразован.',
    pdfPwdTitle: 'Введите пароль',
    pdfPwdPrompt: 'Этот PDF зашифрован. Введите пароль, чтобы открыть его.',
    pdfPwdRetryPrompt: 'Неверный пароль. Попробуйте ещё раз.',
    pdfPwdOk: 'ОК',
    pdfPwdVerifying: 'Проверка пароля…',
    pdfPwdLabel: 'Пароль',
    pdfPwdPlaceholder: 'Введите пароль для открытия',
    pdfPwdShow: 'Показать пароль',
    pdfPwdHide: 'Скрыть пароль',
    pdfDocxLocalCorruptDetail:
      'Файл повреждён или не является корректным PDF, преобразование невозможно.',
    dlgPickSaveDir: 'Выбрать папку сохранения по умолчанию',
    errSaveDirUnusable:
      'Выбранная папка недоступна для записи и не может использоваться как папка сохранения по умолчанию',
  },
  ar: {
    menuTabSave: 'حفظ',
    menuTabVersions: 'سجل الإصدارات',
    menuTabSaveAs: 'حفظ باسم…',
    menuTabPrint: 'طباعة…',
    menuTabRename: 'تغيير الاسم',
    menuTabDuplicate: 'تكرار (نسخ الملف المحفوظ)',
    menuTabSplitBeside: 'تقسيم جنبًا إلى جنب',
    menuTabCopyPath: 'نسخ المسار',
    menuTabCopyName: 'نسخ اسم الملف',
    menuTabReveal: 'إظهار في المجلد',
    menuTabOpenDefault: 'فتح بالتطبيق الافتراضي',
    menuTabMoveLeft: 'نقل إلى اليسار',
    menuTabMoveRight: 'نقل إلى اليمين',
    menuTabCloseOthers: 'إغلاق علامات التبويب الأخرى',
    menuTabCloseRight: 'إغلاق علامات التبويب على اليمين',
    menuTabCloseAll: 'إغلاق جميع علامات التبويب',
    menuTabReopen: 'إعادة فتح علامة التبويب المغلقة',
    menuTabsNotShown: 'علامات التبويب غير المعروضة',
    menuTabPin: 'تثبيت علامة التبويب (إبقاؤها محمّلة)',
    menuTabUnpin: 'إلغاء تثبيت علامة التبويب',
    dlgAddFolderRoot: 'إضافة مجلد إلى الصفحة الرئيسية',
    watchdogTitle: 'المستند يستهلك موارد كثيرة جدًا',
    watchdogBody:
      'يستهلك "{title}" قدرًا كبيرًا من الذاكرة أو المعالج منذ عدة دقائق (الذاكرة {memory} م.ب، المعالج {cpu}%). يمكنك مواصلة الانتظار أو إغلاق هذا المستند (سيُطلب حفظ التغييرات غير المحفوظة أولًا). تم تسجيل بيانات التشخيص.',
    watchdogWait: 'مواصلة الانتظار',
    watchdogClose: 'إغلاق المستند',
    watchdogIgnore: 'عدم التذكير مجددًا',
    watchdogSharedTitle: 'المستندات تستهلك موارد كثيرة جدًا',
    watchdogSharedBody:
      'تتشارك {count} مستندات مفتوحة في محرك عرض واحد، يستهلك قدرًا كبيرًا من الذاكرة أو المعالج منذ عدة دقائق (الإجمالي {memory} م.ب، المعالج {cpu}%). يمكنك مواصلة الانتظار أو إغلاق أي منها (سيُطلب حفظ التغييرات غير المحفوظة أولًا). تم تسجيل بيانات التشخيص.',
    watchdogCloseNamed: 'إغلاق "{title}"',
    rendererGoneTitle: 'توقف مستند بشكل غير متوقع',
    rendererGoneBody:
      'أُغلق «{title}» بشكل غير متوقع ({reason}). قد يحتاج المستند الكبير جدًا إلى ذاكرة أكثر مما هو متاح على هذا الكمبيوتر. أعد فتحه للمحاولة مجددًا أو أغلقه. تم تسجيل معلومات التشخيص.',
    rendererGoneTaskLimit:
      'أُغلق «{title}» بشكل غير متوقع ({reason}). رفض النظام بدء خيوط جديدة لـ GenOffice لأن حد المهام البالغ {limit} قد بُلغ. هذا الحد يضبطه النظام أو البرنامج الذي شغّل GenOffice (cgroup pids.max / systemd TasksMax)، وليس السبب نقصًا في الذاكرة. ستفشل إعادة الفتح مجددًا إلى أن يُرفع الحد أو تُغلق مستندات أخرى. تم تسجيل معلومات التشخيص.',
    rendererGoneReopen: 'إعادة الفتح',
    errFolderRootUnusable: 'لا يمكن قراءة المجلد المحدد',
    menuFile: 'ملف',
    menuSectionNew: 'جديد',
    menuOpenInNewWindow: 'فتح في نافذة جديدة',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'جدول بيانات بلا عنوان',
    untitledDoc: 'مستند بدون عنوان',
    untitledDeck: 'عرض تقديمي بدون عنوان',
    untitledMarkdown: 'Markdown بدون عنوان',
    untitledHtml: 'HTML بدون عنوان',
    untitledWhiteboard: 'لوحة بيضاء بدون عنوان',
    untitledPdf: 'PDF بدون عنوان',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'تصدير بتنسيق PDF…',
    menuExportImages: 'تصدير كصور…',
    menuExportHtml: 'تصدير كملف HTML واحد…',
    menuOpenInDocs: 'التحويل والفتح في Docs',
    menuPrint: 'طباعة…',
    menuOpen: 'فتح…',
    menuSave: 'حفظ',
    menuSaveAs: 'حفظ باسم…',
    menuClose: 'إغلاق',
    menuEdit: 'تحرير',
    menuView: 'عرض',
    menuUiZoomIn: 'تكبير واجهة المستخدم',
    menuUiZoomOut: 'تصغير واجهة المستخدم',
    menuUiZoomReset: 'إعادة تعيين مقياس الواجهة إلى 100%',
    menuWindow: 'نافذة',
    menuHome: 'الصفحة الرئيسية',
    backToHome: 'العودة إلى الصفحة الرئيسية',
    dlgOpenTitle: 'فتح ملف',
    filterSupported: 'الملفات المدعومة',
    filterWord: 'مستندات Word',
    filterExcel: 'مصنفات Excel',
    filterPpt: 'عروض PowerPoint التقديمية',
    filterMarkdown: 'ملفات نصية (Markdown, TXT, JSON)',
    filterHtml: 'مستندات HTML',
    filterWhiteboard: 'مستندات اللوحة البيضاء',
    filterVisio: 'رسومات Visio',
    filterPdf: 'مستندات PDF',
    errBadArgs: 'وسيطات غير صالحة',
    errBadName: 'اسم ملف غير صالح',
    errBadExtension: 'هذه الامتداد غير مدعوم وسيصبح الملف غير قابل للفتح',
    errMissing: 'الملف غير موجود',
    errExists: 'يوجد ملف بالاسم نفسه بالفعل',
    errRenameFailed: 'فشلت إعادة التسمية',
    errPdfSaveAsFailed: 'تعذّر حفظ نسخة PDF',
    errNewTabFailed: 'تعذّر إنشاء المستند الجديد',
    errDuplicateFailed: 'تعذر تكرار الملف',
    errUnsupportedExt: 'ملفات .{ext} غير مدعومة',
    copySuffix: 'نسخة',
    menuHelp: 'تعليمات',
    menuUserGuide: 'دليل المستخدم',
    thirdPartyNotices: 'إشعارات برامج الجهات الخارجية',
    menuExportDocx: 'تصدير كملف Word…',
    btnCancel: 'إلغاء',
    pdfDocxFailedMsg: 'فشل التصدير كملف Word',
    pdfConvertFailedMsg: 'فشل التصدير كملف Markdown / HTML',
    pdfDocxBusyMsg: 'يجري حاليًا تصدير إلى Word. يُرجى الانتظار حتى يكتمل.',
    menuExportPptx: 'تصدير كملف PowerPoint…',
    pdfPptxFailedMsg: 'فشل التصدير كملف PowerPoint',
    pdfPptxBusyMsg: 'هناك عملية تصدير قيد التنفيذ. يرجى الانتظار حتى تكتمل.',
    pdfPptxLocalScannedDetail: 'تم تصدير كل صفحة كصورة؛ النص في الشرائح غير قابل للتحرير.',
    menuExportXlsx: 'تصدير كملف Excel…',
    pdfXlsxFailedMsg: 'فشل التصدير كملف Excel',
    pdfXlsxBusyMsg: 'هناك عملية تصدير قيد التنفيذ. يرجى الانتظار حتى تكتمل.',
    pdfXlsxLocalScannedDetail:
      'لا يمكن تحويل الصفحات الممسوحة ضوئيًا إلى خلايا؛ تحتوي ورقة كل صفحة على صف تنبيه بدلاً من ذلك.',
    pdfXlsxLocalSkippedMsg: 'لم يتم تحويل بعض الصفحات إلى خلايا',
    pdfXlsxLocalSkippedDetail:
      'تعذر تحويل الصفحات {pages} إلى خلايا؛ تحتوي أوراقها على صف تنبيه بدلاً من ذلك.',
    pdfDocxLocalScannedMsg: 'تم اكتشاف مستند ممسوح ضوئيًا',
    pdfMdLocalMissingMsg: 'بعض المحتوى مفقود من ملف Markdown',
    pdfMdLocalScannedDetail:
      'تعذر التعرف على نص قابل للتحرير، لذا لا يحتوي ملف Markdown على محتوى قابل للاستخدام.',
    pdfMdLocalDroppedDetail:
      'تعذر إعادة بناء الصفحة (الصفحات) {pages} بشكل موثوق؛ لا يمكن لـ Markdown حمل الصور، لذا محتواها مفقود.',
    pdfDocxLocalScannedDetail:
      'تم تصدير الصفحات كصور للحفاظ على مظهرها. لم يتم التعرف على أي نص قابل للتحرير.',
    pdfDocxLocalDegradedMsg: 'تم تصدير بعض الصفحات كصور',
    pdfDocxLocalDegradedDetail:
      'تعذّرت إعادة بناء الصفحات {pages} بشكل موثوق، وتم تصديرها كصور لكامل الصفحة.',
    pdfDocxLocalOcrMsg: 'تم تحويل الصفحات الممسوحة ضوئيًا إلى نص قابل للتحرير',
    pdfDocxLocalOcrDetail:
      'الصفحات {pages} كانت صورًا ممسوحة؛ تم استرداد النص عبر OCR المحلي. يُرجى مراجعة النتيجة.',
    pdfDocxLocalEncryptedDetail: 'هذا الملف PDF مشفّر وتعذّر فتحه دون كلمة المرور الصحيحة.',
    pdfDocxLocalUnsupportedEncDetail:
      'يستخدم ملف PDF هذا تشفيرًا قائمًا على الشهادات أو تشفيرًا غير مدعوم ولا يمكن تحويله.',
    pdfPwdTitle: 'إدخال كلمة المرور',
    pdfPwdPrompt: 'هذا الملف PDF مشفّر. أدخل كلمة المرور لفتحه.',
    pdfPwdRetryPrompt: 'كلمة المرور غير صحيحة. حاول مرة أخرى.',
    pdfPwdOk: 'موافق',
    pdfPwdVerifying: 'جارٍ التحقق من كلمة المرور…',
    pdfPwdLabel: 'كلمة المرور',
    pdfPwdPlaceholder: 'أدخل كلمة مرور الفتح',
    pdfPwdShow: 'إظهار كلمة المرور',
    pdfPwdHide: 'إخفاء كلمة المرور',
    pdfDocxLocalCorruptDetail: 'الملف تالف أو ليس ملف PDF صالحًا ولا يمكن تحويله.',
    dlgPickSaveDir: 'اختيار موقع الحفظ الافتراضي',
    errSaveDirUnusable: 'المجلد المحدد غير قابل للكتابة ولا يمكن استخدامه كموقع حفظ افتراضي',
  },
  pt: {
    menuTabSave: 'Salvar',
    menuTabVersions: 'Histórico de versões',
    menuTabSaveAs: 'Salvar como…',
    menuTabPrint: 'Imprimir…',
    menuTabRename: 'Renomear',
    menuTabDuplicate: 'Duplicar (copiar arquivo salvo)',
    menuTabSplitBeside: 'Dividir lado a lado',
    menuTabCopyPath: 'Copiar caminho',
    menuTabCopyName: 'Copiar nome do arquivo',
    menuTabReveal: 'Mostrar na pasta',
    menuTabOpenDefault: 'Abrir com aplicativo padrão',
    menuTabMoveLeft: 'Mover para a esquerda',
    menuTabMoveRight: 'Mover para a direita',
    menuTabCloseOthers: 'Fechar outras abas',
    menuTabCloseRight: 'Fechar abas à direita',
    menuTabCloseAll: 'Fechar todas as abas',
    menuTabReopen: 'Reabrir aba fechada',
    menuTabsNotShown: 'Abas não exibidas',
    menuTabPin: 'Fixar guia (manter carregado)',
    menuTabUnpin: 'Desafixar guia',
    dlgAddFolderRoot: 'Adicionar pasta à página inicial',
    watchdogTitle: 'O documento está consumindo muitos recursos',
    watchdogBody:
      '"{title}" está usando muita memória ou CPU há vários minutos ({memory} MB, {cpu}% de CPU). Você pode aguardar ou fechar o documento (será solicitado que salve as alterações pendentes primeiro). O diagnóstico foi registrado.',
    watchdogWait: 'Continuar aguardando',
    watchdogClose: 'Fechar documento',
    watchdogIgnore: 'Não lembrar novamente',
    watchdogSharedTitle: 'Os documentos estão consumindo muitos recursos',
    watchdogSharedBody:
      '{count} documentos abertos compartilham um único renderizador, que está usando muita memória ou CPU há vários minutos ({memory} MB, {cpu}% de CPU no total). Você pode aguardar ou fechar qualquer um deles (será solicitado que salve as alterações pendentes primeiro). O diagnóstico foi registrado.',
    watchdogCloseNamed: 'Fechar "{title}"',
    rendererGoneTitle: 'Um documento parou inesperadamente',
    rendererGoneBody:
      '“{title}” fechou inesperadamente ({reason}). Um documento muito grande pode precisar de mais memória do que este computador tem livre. Reabra-o para tentar de novo ou feche-o. Os diagnósticos foram registrados.',
    rendererGoneTaskLimit:
      '“{title}” fechou inesperadamente ({reason}). O sistema se recusou a iniciar novas threads para o GenOffice porque o limite de {limit} tarefas foi atingido. Esse limite é definido pelo sistema ou pelo programa que iniciou o GenOffice (cgroup pids.max / systemd TasksMax); não falta memória no computador. Reabrir vai falhar de novo até que o limite seja aumentado ou outros documentos sejam fechados. Os diagnósticos foram registrados.',
    rendererGoneReopen: 'Reabrir',
    errFolderRootUnusable: 'Não é possível ler a pasta selecionada',
    menuFile: 'Arquivo',
    menuSectionNew: 'Novo',
    menuOpenInNewWindow: 'Abrir em nova janela',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Planilha sem título',
    untitledDoc: 'Documento sem título',
    untitledDeck: 'Apresentação sem título',
    untitledMarkdown: 'Markdown sem título',
    untitledHtml: 'HTML sem título',
    untitledWhiteboard: 'Quadro branco sem título',
    untitledPdf: 'PDF sem título',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Exportar como PDF…',
    menuExportImages: 'Exportar como imagens…',
    menuExportHtml: 'Exportar como HTML de arquivo único…',
    menuOpenInDocs: 'Converter e abrir no Docs',
    menuPrint: 'Imprimir…',
    menuOpen: 'Abrir…',
    menuSave: 'Salvar',
    menuSaveAs: 'Salvar Como…',
    menuClose: 'Fechar',
    menuEdit: 'Editar',
    menuView: 'Exibir',
    menuUiZoomIn: 'Aumentar a interface',
    menuUiZoomOut: 'Diminuir a interface',
    menuUiZoomReset: 'Redefinir a escala da interface para 100%',
    menuWindow: 'Janela',
    menuHome: 'Início',
    backToHome: 'Voltar ao início',
    dlgOpenTitle: 'Abrir arquivo',
    filterSupported: 'Arquivos compatíveis',
    filterWord: 'Documentos do Word',
    filterExcel: 'Pastas de trabalho do Excel',
    filterPpt: 'Apresentações do PowerPoint',
    filterMarkdown: 'Arquivos de texto (Markdown, TXT, JSON)',
    filterHtml: 'Documentos HTML',
    filterWhiteboard: 'Documentos de quadro branco',
    filterVisio: 'Desenhos do Visio',
    filterPdf: 'Documentos PDF',
    errBadArgs: 'Argumentos inválidos',
    errBadName: 'Nome de arquivo inválido',
    errBadExtension: 'Essa extensão não é suportada e o arquivo deixaria de abrir',
    errMissing: 'Arquivo não encontrado',
    errExists: 'Já existe um arquivo com esse nome',
    errRenameFailed: 'Falha ao renomear',
    errPdfSaveAsFailed: 'Falha ao salvar a cópia do PDF',
    errNewTabFailed: 'Falha ao criar o novo documento',
    errDuplicateFailed: 'Não foi possível duplicar o arquivo',
    errUnsupportedExt: 'arquivos .{ext} não são suportados',
    copySuffix: 'cópia',
    menuHelp: 'Ajuda',
    menuUserGuide: 'Guia do Usuário',
    thirdPartyNotices: 'Avisos de software de terceiros',
    menuExportDocx: 'Exportar como Word…',
    btnCancel: 'Cancelar',
    pdfDocxFailedMsg: 'Falha ao exportar como Word',
    pdfConvertFailedMsg: 'Falha ao exportar como Markdown / HTML',
    pdfDocxBusyMsg: 'Já há uma exportação para Word em andamento. Aguarde a conclusão.',
    menuExportPptx: 'Exportar como PowerPoint…',
    pdfPptxFailedMsg: 'Falha ao exportar como PowerPoint',
    pdfPptxBusyMsg: 'Já há uma exportação em andamento. Aguarde a conclusão.',
    pdfPptxLocalScannedDetail:
      'Cada página foi exportada como imagem; o texto dos slides não é editável.',
    menuExportXlsx: 'Exportar como Excel…',
    pdfXlsxFailedMsg: 'Falha ao exportar como Excel',
    pdfXlsxBusyMsg: 'Já há uma exportação em andamento. Aguarde a conclusão.',
    pdfXlsxLocalScannedDetail:
      'Páginas digitalizadas não podem ser convertidas em células; a planilha de cada página contém uma linha de aviso.',
    pdfXlsxLocalSkippedMsg: 'Algumas páginas não foram convertidas em células',
    pdfXlsxLocalSkippedDetail:
      'As páginas {pages} não puderam ser convertidas em células; suas planilhas contêm uma linha de aviso.',
    pdfDocxLocalScannedMsg: 'Documento digitalizado detectado',
    pdfMdLocalMissingMsg: 'Falta parte do conteúdo no Markdown',
    pdfMdLocalScannedDetail:
      'Nenhum texto editável pôde ser reconhecido, por isso o arquivo Markdown não tem conteúdo utilizável.',
    pdfMdLocalDroppedDetail:
      'A(s) página(s) {pages} não puderam ser reconstruídas com confiança; o Markdown não comporta imagens, então o conteúdo delas está ausente.',
    pdfDocxLocalScannedDetail:
      'As páginas foram exportadas como imagens para preservar a aparência. Não foi possível reconhecer texto editável.',
    pdfDocxLocalDegradedMsg: 'Algumas páginas foram exportadas como imagens',
    pdfDocxLocalDegradedDetail:
      'As páginas {pages} não puderam ser reconstruídas de forma confiável e foram exportadas como imagens de página inteira.',
    pdfDocxLocalOcrMsg: 'Páginas digitalizadas convertidas em texto editável',
    pdfDocxLocalOcrDetail:
      'As páginas {pages} eram digitalizações; o texto foi recuperado com OCR local. Revise o resultado.',
    pdfDocxLocalEncryptedDetail:
      'Este PDF está criptografado e não pôde ser aberto sem a senha correta.',
    pdfDocxLocalUnsupportedEncDetail:
      'Este PDF usa criptografia baseada em certificado ou outra criptografia sem suporte e não pode ser convertido.',
    pdfPwdTitle: 'Digitar senha',
    pdfPwdPrompt: 'Este PDF está criptografado. Digite a senha para abri-lo.',
    pdfPwdRetryPrompt: 'Senha incorreta. Tente novamente.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Verificando a senha…',
    pdfPwdLabel: 'Senha',
    pdfPwdPlaceholder: 'Digite a senha de abertura',
    pdfPwdShow: 'Mostrar senha',
    pdfPwdHide: 'Ocultar senha',
    pdfDocxLocalCorruptDetail:
      'O arquivo está danificado ou não é um PDF válido e não pode ser convertido.',
    dlgPickSaveDir: 'Escolher local de salvamento padrão',
    errSaveDirUnusable:
      'A pasta selecionada não permite gravação e não pode ser usada como local de salvamento padrão',
  },
  it: {
    menuTabSave: 'Salva',
    menuTabVersions: 'Cronologia versioni',
    menuTabSaveAs: 'Salva con nome…',
    menuTabPrint: 'Stampa…',
    menuTabRename: 'Rinomina',
    menuTabDuplicate: 'Duplica (copia il file salvato)',
    menuTabSplitBeside: 'Affianca',
    menuTabCopyPath: 'Copia percorso',
    menuTabCopyName: 'Copia nome file',
    menuTabReveal: 'Mostra nella cartella',
    menuTabOpenDefault: "Apri con l'applicazione predefinita",
    menuTabMoveLeft: 'Sposta a sinistra',
    menuTabMoveRight: 'Sposta a destra',
    menuTabCloseOthers: 'Chiudi altre schede',
    menuTabCloseRight: 'Chiudi schede a destra',
    menuTabCloseAll: 'Chiudi tutte le schede',
    menuTabReopen: 'Riapri scheda chiusa',
    menuTabsNotShown: 'Schede non visibili',
    menuTabPin: 'Fissa scheda (mantieni caricata)',
    menuTabUnpin: 'Sblocca scheda',
    dlgAddFolderRoot: 'Aggiungi cartella alla Home',
    watchdogTitle: 'Il documento sta usando troppe risorse',
    watchdogBody:
      '"{title}" sta usando molta memoria o CPU da diversi minuti ({memory} MB, {cpu}% CPU). Puoi continuare ad attendere o chiudere il documento (ti verrà chiesto prima di salvare le modifiche non salvate). La diagnostica è stata registrata.',
    watchdogWait: 'Continua ad attendere',
    watchdogClose: 'Chiudi documento',
    watchdogIgnore: 'Non ricordare più',
    watchdogSharedTitle: 'I documenti stanno usando troppe risorse',
    watchdogSharedBody:
      '{count} documenti aperti condividono un unico renderer, che sta usando molta memoria o CPU da diversi minuti ({memory} MB, {cpu}% CPU in totale). Puoi continuare ad attendere o chiudere uno di essi (ti verrà chiesto prima di salvare le modifiche non salvate). La diagnostica è stata registrata.',
    watchdogCloseNamed: 'Chiudi "{title}"',
    rendererGoneTitle: 'Un documento si è interrotto inaspettatamente',
    rendererGoneBody:
      '«{title}» si è chiuso inaspettatamente ({reason}). Un documento molto grande può richiedere più memoria di quella libera su questo computer. Riaprilo per riprovare oppure chiudilo. La diagnostica è stata registrata.',
    rendererGoneTaskLimit:
      '«{title}» si è chiuso inaspettatamente ({reason}). Il sistema ha rifiutato di avviare nuovi thread per GenOffice perché è stato raggiunto il limite di {limit} attività. Questo limite è impostato dal sistema o dal programma che ha avviato GenOffice (cgroup pids.max / systemd TasksMax); al computer non manca memoria. La riapertura fallirà di nuovo finché il limite non viene alzato o non vengono chiusi altri documenti. La diagnostica è stata registrata.',
    rendererGoneReopen: 'Riapri',
    errFolderRootUnusable: 'Impossibile leggere la cartella selezionata',
    menuFile: 'File',
    menuSectionNew: 'Nuovo',
    menuOpenInNewWindow: 'Apri in una nuova finestra',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Foglio di calcolo senza titolo',
    untitledDoc: 'Documento senza titolo',
    untitledDeck: 'Presentazione senza titolo',
    untitledMarkdown: 'Markdown senza titolo',
    untitledHtml: 'HTML senza titolo',
    untitledWhiteboard: 'Lavagna senza titolo',
    untitledPdf: 'PDF senza titolo',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Esporta come PDF…',
    menuExportImages: 'Esporta come immagini…',
    menuExportHtml: 'Esporta come HTML a file singolo…',
    menuOpenInDocs: 'Converti e apri in Docs',
    menuPrint: 'Stampa…',
    menuOpen: 'Apri…',
    menuSave: 'Salva',
    menuSaveAs: 'Salva con nome…',
    menuClose: 'Chiudi',
    menuEdit: 'Modifica',
    menuView: 'Visualizza',
    menuUiZoomIn: 'Ingrandisci interfaccia',
    menuUiZoomOut: 'Riduci interfaccia',
    menuUiZoomReset: "Reimposta la scala dell'interfaccia al 100%",
    menuWindow: 'Finestra',
    menuHome: 'Home',
    backToHome: 'Torna alla Home',
    dlgOpenTitle: 'Apri file',
    filterSupported: 'File supportati',
    filterWord: 'Documenti Word',
    filterExcel: 'Cartelle di lavoro Excel',
    filterPpt: 'Presentazioni PowerPoint',
    filterMarkdown: 'File di testo (Markdown, TXT, JSON)',
    filterHtml: 'Documenti HTML',
    filterWhiteboard: 'Documenti lavagna',
    filterVisio: 'Disegni di Visio',
    filterPdf: 'Documenti PDF',
    errBadArgs: 'Argomenti non validi',
    errBadName: 'Nome file non valido',
    errBadExtension: 'Questa estensione non è supportata e il file non si aprirebbe più',
    errMissing: 'File non trovato',
    errExists: 'Esiste già un file con questo nome',
    errRenameFailed: 'Impossibile rinominare',
    errPdfSaveAsFailed: 'Impossibile salvare la copia del PDF',
    errNewTabFailed: 'Impossibile creare il nuovo documento',
    errDuplicateFailed: 'Impossibile duplicare il file',
    errUnsupportedExt: 'i file .{ext} non sono supportati',
    copySuffix: 'copia',
    menuHelp: 'Aiuto',
    menuUserGuide: "Guida dell'utente",
    thirdPartyNotices: 'Note sul software di terze parti',
    menuExportDocx: 'Esporta come Word…',
    btnCancel: 'Annulla',
    pdfDocxFailedMsg: 'Esportazione in Word non riuscita',
    pdfConvertFailedMsg: 'Esportazione in Markdown / HTML non riuscita',
    pdfDocxBusyMsg: "Un'esportazione in Word è già in corso. Attendi il completamento.",
    menuExportPptx: 'Esporta come PowerPoint…',
    pdfPptxFailedMsg: 'Esportazione come PowerPoint non riuscita',
    pdfPptxBusyMsg: "Un'esportazione è già in corso. Attendere che finisca.",
    pdfPptxLocalScannedDetail:
      'Ogni pagina è stata esportata come immagine; il testo delle diapositive non è modificabile.',
    menuExportXlsx: 'Esporta come Excel…',
    pdfXlsxFailedMsg: 'Esportazione come Excel non riuscita',
    pdfXlsxBusyMsg: "Un'esportazione è già in corso. Attendere che finisca.",
    pdfXlsxLocalScannedDetail:
      'Le pagine scansionate non possono essere convertite in celle; il foglio di ogni pagina contiene una riga di avviso.',
    pdfXlsxLocalSkippedMsg: 'Alcune pagine non sono state convertite in celle',
    pdfXlsxLocalSkippedDetail:
      'Le pagine {pages} non hanno potuto essere convertite in celle; i loro fogli contengono una riga di avviso.',
    pdfDocxLocalScannedMsg: 'Rilevato documento scansionato',
    pdfMdLocalMissingMsg: 'Nel Markdown manca parte del contenuto',
    pdfMdLocalScannedDetail:
      'Non è stato riconosciuto testo modificabile, quindi il file Markdown non ha contenuto utilizzabile.',
    pdfMdLocalDroppedDetail:
      'Le pagine {pages} non sono state ricostruite in modo affidabile; il Markdown non può contenere immagini, quindi il loro contenuto manca.',
    pdfDocxLocalScannedDetail:
      "Le pagine sono state esportate come immagini per preservarne l'aspetto. Non è stato possibile riconoscere testo modificabile.",
    pdfDocxLocalDegradedMsg: 'Alcune pagine sono state esportate come immagini',
    pdfDocxLocalDegradedDetail:
      'Non è stato possibile ricostruire in modo affidabile le pagine {pages}; sono state esportate come immagini a pagina intera.',
    pdfDocxLocalOcrMsg: 'Pagine scansionate convertite in testo modificabile',
    pdfDocxLocalOcrDetail:
      'Le pagine {pages} erano scansioni; il testo è stato recuperato con OCR locale. Si consiglia di rileggere il risultato.',
    pdfDocxLocalEncryptedDetail:
      'Questo PDF è crittografato e non è stato possibile aprirlo senza la password corretta.',
    pdfDocxLocalUnsupportedEncDetail:
      'Questo PDF usa una crittografia basata su certificati o comunque non supportata e non può essere convertito.',
    pdfPwdTitle: 'Inserisci password',
    pdfPwdPrompt: 'Questo PDF è crittografato. Inserisci la password per aprirlo.',
    pdfPwdRetryPrompt: 'Password errata. Riprova.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Verifica della password…',
    pdfPwdLabel: 'Password',
    pdfPwdPlaceholder: 'Inserisci la password di apertura',
    pdfPwdShow: 'Mostra password',
    pdfPwdHide: 'Nascondi password',
    pdfDocxLocalCorruptDetail:
      'Il file è danneggiato o non è un PDF valido e non può essere convertito.',
    dlgPickSaveDir: 'Scegli la posizione di salvataggio predefinita',
    errSaveDirUnusable:
      'La cartella selezionata non è scrivibile e non può essere usata come posizione di salvataggio predefinita',
  },
  pl: {
    menuTabSave: 'Zapisz',
    menuTabVersions: 'Historia wersji',
    menuTabSaveAs: 'Zapisz jako…',
    menuTabPrint: 'Drukuj…',
    menuTabRename: 'Zmień nazwę',
    menuTabDuplicate: 'Powiel (skopiuj zapisany plik)',
    menuTabSplitBeside: 'Podziel obok siebie',
    menuTabCopyPath: 'Kopiuj ścieżkę',
    menuTabCopyName: 'Kopiuj nazwę pliku',
    menuTabReveal: 'Pokaż w folderze',
    menuTabOpenDefault: 'Otwórz w domyślnej aplikacji',
    menuTabMoveLeft: 'Przesuń w lewo',
    menuTabMoveRight: 'Przesuń w prawo',
    menuTabCloseOthers: 'Zamknij inne karty',
    menuTabCloseRight: 'Zamknij karty po prawej',
    menuTabCloseAll: 'Zamknij wszystkie karty',
    menuTabReopen: 'Otwórz ponownie zamkniętą kartę',
    menuTabsNotShown: 'Niewidoczne karty',
    menuTabPin: 'Przypnij kartę (nie usypiaj)',
    menuTabUnpin: 'Odepnij kartę',
    dlgAddFolderRoot: 'Dodaj folder do strony głównej',
    watchdogTitle: 'Dokument zużywa zbyt dużo zasobów',
    watchdogBody:
      '„{title}” od kilku minut zużywa dużo pamięci lub procesora ({memory} MB, {cpu}% CPU). Możesz dalej czekać albo zamknąć dokument (najpierw pojawi się pytanie o zapisanie niezapisanych zmian). Dane diagnostyczne zostały zapisane.',
    watchdogWait: 'Czekaj dalej',
    watchdogClose: 'Zamknij dokument',
    watchdogIgnore: 'Nie przypominaj ponownie',
    watchdogSharedTitle: 'Dokumenty zużywają zbyt dużo zasobów',
    watchdogSharedBody:
      'Otwarte dokumenty ({count}) współdzielą jeden proces renderowania, który od kilku minut zużywa dużo pamięci lub procesora (łącznie {memory} MB, {cpu}% CPU). Możesz dalej czekać albo zamknąć dowolny z nich (najpierw pojawi się pytanie o zapisanie niezapisanych zmian). Dane diagnostyczne zostały zapisane.',
    watchdogCloseNamed: 'Zamknij „{title}”',
    rendererGoneTitle: 'Dokument nieoczekiwanie przestał działać',
    rendererGoneBody:
      '„{title}” zamknął się nieoczekiwanie ({reason}). Bardzo duży dokument może potrzebować więcej pamięci, niż ten komputer ma wolnej. Otwórz go ponownie albo zamknij. Diagnostyka została zapisana.',
    rendererGoneTaskLimit:
      '„{title}” zamknął się nieoczekiwanie ({reason}). System odmówił uruchomienia nowych wątków dla GenOffice, ponieważ osiągnięto limit {limit} zadań. Ten limit ustawia system albo program, który uruchomił GenOffice (cgroup pids.max / systemd TasksMax); komputerowi nie brakuje pamięci. Ponowne otwarcie znów się nie powiedzie, dopóki limit nie zostanie podniesiony lub inne dokumenty nie zostaną zamknięte. Diagnostyka została zapisana.',
    rendererGoneReopen: 'Otwórz ponownie',
    errFolderRootUnusable: 'Nie można odczytać wybranego folderu',
    menuFile: 'Plik',
    menuSectionNew: 'Nowy',
    menuOpenInNewWindow: 'Otwórz w nowym oknie',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Arkusz bez tytułu',
    untitledDoc: 'Dokument bez tytułu',
    untitledDeck: 'Prezentacja bez tytułu',
    untitledMarkdown: 'Markdown bez tytułu',
    untitledHtml: 'HTML bez tytułu',
    untitledWhiteboard: 'Tablica bez tytułu',
    untitledPdf: 'PDF bez tytułu',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Eksportuj jako PDF…',
    menuExportImages: 'Eksportuj jako obrazy…',
    menuExportHtml: 'Eksportuj jako pojedynczy plik HTML…',
    menuOpenInDocs: 'Konwertuj i otwórz w Docs',
    menuPrint: 'Drukuj…',
    menuOpen: 'Otwórz…',
    menuSave: 'Zapisz',
    menuSaveAs: 'Zapisz jako…',
    menuClose: 'Zamknij',
    menuEdit: 'Edycja',
    menuView: 'Widok',
    menuUiZoomIn: 'Powiększ interfejs',
    menuUiZoomOut: 'Pomniejsz interfejs',
    menuUiZoomReset: 'Resetuj skalę interfejsu do 100%',
    menuWindow: 'Okno',
    menuHome: 'Strona główna',
    backToHome: 'Wróć do strony głównej',
    dlgOpenTitle: 'Otwieranie pliku',
    filterSupported: 'Obsługiwane pliki',
    filterWord: 'Dokumenty programu Word',
    filterExcel: 'Skoroszyty programu Excel',
    filterPpt: 'Prezentacje programu PowerPoint',
    filterMarkdown: 'Pliki tekstowe (Markdown, TXT, JSON)',
    filterHtml: 'Dokumenty HTML',
    filterWhiteboard: 'Dokumenty tablicy',
    filterVisio: 'Rysunki programu Visio',
    filterPdf: 'Dokumenty PDF',
    errBadArgs: 'Nieprawidłowe argumenty',
    errBadName: 'Nieprawidłowa nazwa pliku',
    errBadExtension: 'To rozszerzenie nie jest obsługiwane i plik przestałby się otwierać',
    errMissing: 'Nie znaleziono pliku',
    errExists: 'Plik o tej nazwie już istnieje',
    errRenameFailed: 'Nie udało się zmienić nazwy',
    errPdfSaveAsFailed: 'Nie udało się zapisać kopii PDF',
    errNewTabFailed: 'Nie udało się utworzyć nowego dokumentu',
    errDuplicateFailed: 'Nie udało się zduplikować pliku',
    errUnsupportedExt: 'pliki .{ext} nie są obsługiwane',
    copySuffix: 'kopia',
    menuHelp: 'Pomoc',
    menuUserGuide: 'Podręcznik użytkownika',
    thirdPartyNotices: 'Informacje o oprogramowaniu innych firm',
    menuExportDocx: 'Eksportuj jako Word…',
    btnCancel: 'Anuluj',
    pdfDocxFailedMsg: 'Eksport do formatu Word nie powiódł się',
    pdfConvertFailedMsg: 'Eksport do formatu Markdown / HTML nie powiódł się',
    pdfDocxBusyMsg: 'Eksport do formatu Word już trwa. Poczekaj na jego zakończenie.',
    menuExportPptx: 'Eksportuj jako PowerPoint…',
    pdfPptxFailedMsg: 'Eksport jako PowerPoint nie powiódł się',
    pdfPptxBusyMsg: 'Eksport już trwa. Poczekaj na jego zakończenie.',
    pdfPptxLocalScannedDetail:
      'Każda strona została wyeksportowana jako obraz; tekst na slajdach nie jest edytowalny.',
    menuExportXlsx: 'Eksportuj jako Excel…',
    pdfXlsxFailedMsg: 'Eksport jako Excel nie powiódł się',
    pdfXlsxBusyMsg: 'Eksport już trwa. Poczekaj na jego zakończenie.',
    pdfXlsxLocalScannedDetail:
      'Zeskanowanych stron nie można przekształcić w komórki; arkusz każdej strony zawiera wiersz z informacją.',
    pdfXlsxLocalSkippedMsg: 'Niektóre strony nie zostały przekształcone w komórki',
    pdfXlsxLocalSkippedDetail:
      'Stron {pages} nie udało się przekształcić w komórki; ich arkusze zawierają wiersz z informacją.',
    pdfDocxLocalScannedMsg: 'Wykryto zeskanowany dokument',
    pdfMdLocalMissingMsg: 'W pliku Markdown brakuje części treści',
    pdfMdLocalScannedDetail:
      'Nie rozpoznano edytowalnego tekstu, więc plik Markdown nie zawiera użytecznej treści.',
    pdfMdLocalDroppedDetail:
      'Stron {pages} nie udało się wiarygodnie odtworzyć; Markdown nie może zawierać obrazów, więc ich treści brakuje.',
    pdfDocxLocalScannedDetail:
      'Strony zostały wyeksportowane jako obrazy, aby zachować ich wygląd. Nie udało się rozpoznać edytowalnego tekstu.',
    pdfDocxLocalDegradedMsg: 'Niektóre strony wyeksportowano jako obrazy',
    pdfDocxLocalDegradedDetail:
      'Stron {pages} nie udało się wiarygodnie odtworzyć; wyeksportowano je jako obrazy całych stron.',
    pdfDocxLocalOcrMsg: 'Zeskanowane strony przekonwertowano na edytowalny tekst',
    pdfDocxLocalOcrDetail:
      'Strony {pages} były skanami; tekst odzyskano lokalnym OCR. Sprawdź wynik.',
    pdfDocxLocalEncryptedDetail:
      'Ten PDF jest zaszyfrowany i nie można go otworzyć bez prawidłowego hasła.',
    pdfDocxLocalUnsupportedEncDetail:
      'Ten PDF używa szyfrowania opartego na certyfikatach lub innego nieobsługiwanego szyfrowania i nie można go przekonwertować.',
    pdfPwdTitle: 'Wprowadź hasło',
    pdfPwdPrompt: 'Ten PDF jest zaszyfrowany. Wprowadź hasło, aby go otworzyć.',
    pdfPwdRetryPrompt: 'Nieprawidłowe hasło. Spróbuj ponownie.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Weryfikowanie hasła…',
    pdfPwdLabel: 'Hasło',
    pdfPwdPlaceholder: 'Wprowadź hasło otwarcia',
    pdfPwdShow: 'Pokaż hasło',
    pdfPwdHide: 'Ukryj hasło',
    pdfDocxLocalCorruptDetail:
      'Plik jest uszkodzony lub nie jest prawidłowym plikiem PDF i nie można go przekonwertować.',
    dlgPickSaveDir: 'Wybierz domyślną lokalizację zapisu',
    errSaveDirUnusable:
      'Wybrany folder nie pozwala na zapis i nie może być domyślną lokalizacją zapisu',
  },
  cs: {
    menuTabSave: 'Uložit',
    menuTabVersions: 'Historie verzí',
    menuTabSaveAs: 'Uložit jako…',
    menuTabPrint: 'Tisk…',
    menuTabRename: 'Přejmenovat',
    menuTabDuplicate: 'Duplikovat (zkopírovat uložený soubor)',
    menuTabSplitBeside: 'Rozdělit vedle sebe',
    menuTabCopyPath: 'Kopírovat cestu',
    menuTabCopyName: 'Kopírovat název souboru',
    menuTabReveal: 'Zobrazit ve složce',
    menuTabOpenDefault: 'Otevřít ve výchozí aplikaci',
    menuTabMoveLeft: 'Přesunout vlevo',
    menuTabMoveRight: 'Přesunout vpravo',
    menuTabCloseOthers: 'Zavřít ostatní karty',
    menuTabCloseRight: 'Zavřít karty vpravo',
    menuTabCloseAll: 'Zavřít všechny karty',
    menuTabReopen: 'Znovu otevřít zavřenou kartu',
    menuTabsNotShown: 'Nezobrazené karty',
    menuTabPin: 'Připnout kartu (neuspávat)',
    menuTabUnpin: 'Odepnout kartu',
    dlgAddFolderRoot: 'Přidat složku na domovskou stránku',
    watchdogTitle: 'Dokument spotřebovává příliš mnoho prostředků',
    watchdogBody:
      '„{title}“ už několik minut využívá hodně paměti nebo procesoru ({memory} MB, {cpu} % CPU). Můžete dál čekat, nebo dokument zavřít (u neuložených změn se nejdřív zeptáme na uložení). Diagnostika byla zaznamenána.',
    watchdogWait: 'Dál čekat',
    watchdogClose: 'Zavřít dokument',
    watchdogIgnore: 'Znovu nepřipomínat',
    watchdogSharedTitle: 'Dokumenty spotřebovávají příliš mnoho prostředků',
    watchdogSharedBody:
      'Otevřené dokumenty ({count}) sdílejí jeden renderer, který už několik minut využívá hodně paměti nebo procesoru (celkem {memory} MB, {cpu} % CPU). Můžete dál čekat, nebo zavřít kterýkoli z nich (u neuložených změn se nejdřív zeptáme na uložení). Diagnostika byla zaznamenána.',
    watchdogCloseNamed: 'Zavřít „{title}“',
    rendererGoneTitle: 'Dokument se neočekávaně zastavil',
    rendererGoneBody:
      '„{title}“ se neočekávaně zavřel ({reason}). Velmi velký dokument může potřebovat víc paměti, než má tento počítač volné. Otevřete ho znovu, nebo ho zavřete. Diagnostika byla zaznamenána.',
    rendererGoneTaskLimit:
      '„{title}“ se neočekávaně zavřel ({reason}). Systém odmítl spustit nová vlákna pro GenOffice, protože byl dosažen limit {limit} úloh. Tento limit nastavuje systém nebo program, který GenOffice spustil (cgroup pids.max / systemd TasksMax); počítači nechybí paměť. Opětovné otevření znovu selže, dokud se limit nezvýší nebo se nezavřou jiné dokumenty. Diagnostika byla zaznamenána.',
    rendererGoneReopen: 'Otevřít znovu',
    errFolderRootUnusable: 'Vybranou složku nelze načíst',
    menuFile: 'Soubor',
    menuSectionNew: 'Nový',
    menuOpenInNewWindow: 'Otevřít v novém okně',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Sešit bez názvu',
    untitledDoc: 'Dokument bez názvu',
    untitledDeck: 'Prezentace bez názvu',
    untitledMarkdown: 'Markdown bez názvu',
    untitledHtml: 'HTML bez názvu',
    untitledWhiteboard: 'Tabule bez názvu',
    untitledPdf: 'PDF bez názvu',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Exportovat jako PDF…',
    menuExportImages: 'Exportovat jako obrázky…',
    menuExportHtml: 'Exportovat jako samostatné HTML…',
    menuOpenInDocs: 'Převést a otevřít v Docs',
    menuPrint: 'Tisk…',
    menuOpen: 'Otevřít…',
    menuSave: 'Uložit',
    menuSaveAs: 'Uložit jako…',
    menuClose: 'Zavřít',
    menuEdit: 'Úpravy',
    menuView: 'Zobrazení',
    menuUiZoomIn: 'Zvětšit rozhraní',
    menuUiZoomOut: 'Zmenšit rozhraní',
    menuUiZoomReset: 'Obnovit měřítko rozhraní na 100%',
    menuWindow: 'Okno',
    menuHome: 'Domů',
    backToHome: 'Zpět na domovskou stránku',
    dlgOpenTitle: 'Otevřít soubor',
    filterSupported: 'Podporované soubory',
    filterWord: 'Dokumenty Word',
    filterExcel: 'Sešity Excel',
    filterPpt: 'Prezentace PowerPoint',
    filterMarkdown: 'Textové soubory (Markdown, TXT, JSON)',
    filterHtml: 'Dokumenty HTML',
    filterWhiteboard: 'Dokumenty tabule',
    filterVisio: 'Výkresy Visia',
    filterPdf: 'Dokumenty PDF',
    errBadArgs: 'Neplatné argumenty',
    errBadName: 'Neplatný název souboru',
    errBadExtension: 'Toto rozšíření není podporováno a soubor by se neotevíral',
    errMissing: 'Soubor nebyl nalezen',
    errExists: 'Soubor s tímto názvem už existuje',
    errRenameFailed: 'Přejmenování se nezdařilo',
    errPdfSaveAsFailed: 'Kopii PDF se nepodařilo uložit',
    errNewTabFailed: 'Nový dokument se nepodařilo vytvořit',
    errDuplicateFailed: 'Soubor se nepodařilo duplikovat',
    errUnsupportedExt: 'Soubory .{ext} nejsou podporovány',
    copySuffix: 'kopie',
    menuHelp: 'Nápověda',
    menuUserGuide: 'Uživatelská příručka',
    thirdPartyNotices: 'Informace o softwaru třetích stran',
    menuExportDocx: 'Exportovat jako Word…',
    btnCancel: 'Zrušit',
    pdfDocxFailedMsg: 'Export do Wordu se nezdařil',
    pdfConvertFailedMsg: 'Export do Markdown / HTMLu se nezdařil',
    pdfDocxBusyMsg: 'Export do Wordu už probíhá. Počkejte, až se dokončí.',
    menuExportPptx: 'Exportovat jako PowerPoint…',
    pdfPptxFailedMsg: 'Export do PowerPointu se nezdařil',
    pdfPptxBusyMsg: 'Export už probíhá. Počkejte, až se dokončí.',
    pdfPptxLocalScannedDetail:
      'Každá stránka byla exportována jako celostránkový obrázek; text na snímcích nelze upravovat.',
    menuExportXlsx: 'Exportovat jako Excel…',
    pdfXlsxFailedMsg: 'Export do Excelu se nezdařil',
    pdfXlsxBusyMsg: 'Export už probíhá. Počkejte, až se dokončí.',
    pdfXlsxLocalScannedDetail:
      'Naskenované stránky nelze převést na buňky; list každé stránky místo toho obsahuje řádek s upozorněním.',
    pdfXlsxLocalSkippedMsg: 'Některé stránky nebyly převedeny na buňky',
    pdfXlsxLocalSkippedDetail:
      'Stránky {pages} nebylo možné převést na buňky; jejich listy místo toho obsahují řádek s upozorněním.',
    pdfDocxLocalScannedMsg: 'Zjištěn naskenovaný dokument',
    pdfMdLocalMissingMsg: 'V Markdownu chybí část obsahu',
    pdfMdLocalScannedDetail:
      'Nepodařilo se rozpoznat upravitelný text, soubor Markdown proto neobsahuje použitelný obsah.',
    pdfMdLocalDroppedDetail:
      'Stránky {pages} se nepodařilo spolehlivě rekonstruovat; Markdown nemůže obsahovat obrázky, takže jejich obsah chybí.',
    pdfDocxLocalScannedDetail:
      'Stránky byly exportovány jako obrázky, aby se zachoval jejich vzhled; nepodařilo se rozpoznat žádný upravitelný text.',
    pdfDocxLocalDegradedMsg: 'Některé stránky byly exportovány jako obrázky',
    pdfDocxLocalDegradedDetail:
      'Stránky {pages} nebylo možné spolehlivě rekonstruovat a byly exportovány jako celostránkové obrázky.',
    pdfDocxLocalOcrMsg: 'Naskenované stránky převedeny na upravitelný text',
    pdfDocxLocalOcrDetail:
      'Stránky {pages} byly skeny; jejich text byl obnoven pomocí OCR v zařízení. Výsledek si prosím zkontrolujte.',
    pdfDocxLocalEncryptedDetail: 'Toto PDF je šifrované a bez správného hesla ho nelze otevřít.',
    pdfDocxLocalUnsupportedEncDetail:
      'Toto PDF používá šifrování založené na certifikátu nebo jiné nepodporované šifrování a nelze ho převést.',
    pdfPwdTitle: 'Zadejte heslo',
    pdfPwdPrompt: 'Toto PDF je šifrované. Pro otevření zadejte heslo.',
    pdfPwdRetryPrompt: 'Nesprávné heslo. Zkuste to znovu.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Ověřování hesla…',
    pdfPwdLabel: 'Heslo',
    pdfPwdPlaceholder: 'Zadejte heslo pro otevření',
    pdfPwdShow: 'Zobrazit heslo',
    pdfPwdHide: 'Skrýt heslo',
    pdfDocxLocalCorruptDetail: 'Soubor je poškozený nebo není platným PDF a nelze ho převést.',
    dlgPickSaveDir: 'Zvolte výchozí umístění pro ukládání',
    errSaveDirUnusable:
      'Do vybrané složky nelze zapisovat a nelze ji použít jako výchozí umístění pro ukládání',
  },
  nl: {
    menuTabSave: 'Opslaan',
    menuTabVersions: 'Versiegeschiedenis',
    menuTabSaveAs: 'Opslaan als…',
    menuTabPrint: 'Afdrukken…',
    menuTabRename: 'Naam wijzigen',
    menuTabDuplicate: 'Dupliceren (opgeslagen bestand kopiëren)',
    menuTabSplitBeside: 'Naast elkaar splitsen',
    menuTabCopyPath: 'Pad kopiëren',
    menuTabCopyName: 'Bestandsnaam kopiëren',
    menuTabReveal: 'Weergeven in map',
    menuTabOpenDefault: 'Openen met standaardapp',
    menuTabMoveLeft: 'Naar links verplaatsen',
    menuTabMoveRight: 'Naar rechts verplaatsen',
    menuTabCloseOthers: 'Andere tabbladen sluiten',
    menuTabCloseRight: 'Tabbladen rechts sluiten',
    menuTabCloseAll: 'Alle tabbladen sluiten',
    menuTabReopen: 'Gesloten tabblad opnieuw openen',
    menuTabsNotShown: 'Niet-zichtbare tabbladen',
    menuTabPin: 'Tabblad vastmaken (geladen houden)',
    menuTabUnpin: 'Tabblad losmaken',
    dlgAddFolderRoot: 'Map toevoegen aan startpagina',
    watchdogTitle: 'Document gebruikt te veel systeembronnen',
    watchdogBody:
      '"{title}" gebruikt al enkele minuten veel geheugen of CPU ({memory} MB, {cpu}% CPU). U kunt blijven wachten of het document sluiten (bij niet-opgeslagen wijzigingen wordt eerst gevraagd of u wilt opslaan). Diagnostische gegevens zijn vastgelegd.',
    watchdogWait: 'Blijven wachten',
    watchdogClose: 'Document sluiten',
    watchdogIgnore: 'Niet opnieuw herinneren',
    watchdogSharedTitle: 'Documenten gebruiken te veel systeembronnen',
    watchdogSharedBody:
      '{count} geopende documenten delen één renderer, die al enkele minuten veel geheugen of CPU gebruikt (samen {memory} MB, {cpu}% CPU). U kunt blijven wachten of een van de documenten sluiten (bij niet-opgeslagen wijzigingen wordt eerst gevraagd of u wilt opslaan). Diagnostische gegevens zijn vastgelegd.',
    watchdogCloseNamed: '"{title}" sluiten',
    rendererGoneTitle: 'Een document is onverwacht gestopt',
    rendererGoneBody:
      '‘{title}’ is onverwacht gesloten ({reason}). Een heel groot document kan meer geheugen nodig hebben dan deze computer vrij heeft. Open het opnieuw of sluit het. De diagnose is vastgelegd.',
    rendererGoneTaskLimit:
      '‘{title}’ is onverwacht gesloten ({reason}). Het systeem weigerde nieuwe threads voor GenOffice te starten omdat de limiet van {limit} taken was bereikt. Deze limiet is ingesteld door het systeem of door het programma dat GenOffice heeft gestart (cgroup pids.max / systemd TasksMax); de computer heeft geen geheugentekort. Opnieuw openen mislukt weer totdat de limiet is verhoogd of andere documenten zijn gesloten. De diagnose is vastgelegd.',
    rendererGoneReopen: 'Opnieuw openen',
    errFolderRootUnusable: 'De geselecteerde map kan niet worden gelezen',
    menuFile: 'Bestand',
    menuSectionNew: 'Nieuw',
    menuOpenInNewWindow: 'Openen in nieuw venster',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Naamloze spreadsheet',
    untitledDoc: 'Naamloos document',
    untitledDeck: 'Naamloze presentatie',
    untitledMarkdown: 'Naamloos Markdown',
    untitledHtml: 'Naamloos HTML',
    untitledWhiteboard: 'Naamloos whiteboard',
    untitledPdf: 'Naamloze PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Exporteren als PDF…',
    menuExportImages: 'Exporteren als afbeeldingen…',
    menuExportHtml: 'Exporteren als één HTML-bestand…',
    menuOpenInDocs: 'Converteren en openen in Docs',
    menuPrint: 'Afdrukken…',
    menuOpen: 'Openen…',
    menuSave: 'Opslaan',
    menuSaveAs: 'Opslaan als…',
    menuClose: 'Sluiten',
    menuEdit: 'Bewerken',
    menuView: 'Beeld',
    menuUiZoomIn: 'Interface vergroten',
    menuUiZoomOut: 'Interface verkleinen',
    menuUiZoomReset: 'Interfaceschaal herstellen naar 100%',
    menuWindow: 'Venster',
    menuHome: 'Start',
    backToHome: 'Terug naar start',
    dlgOpenTitle: 'Bestand openen',
    filterSupported: 'Ondersteunde bestanden',
    filterWord: 'Word-documenten',
    filterExcel: 'Excel-werkmappen',
    filterPpt: 'PowerPoint-presentaties',
    filterMarkdown: 'Tekstbestanden (Markdown, TXT, JSON)',
    filterHtml: 'HTML-documenten',
    filterWhiteboard: 'Whiteboard-documenten',
    filterVisio: 'Visio-tekeningen',
    filterPdf: 'PDF-documenten',
    errBadArgs: 'Ongeldige argumenten',
    errBadName: 'Ongeldige bestandsnaam',
    errBadExtension: 'Die extensie wordt niet ondersteund en het bestand zou niet meer openen',
    errMissing: 'Bestand niet gevonden',
    errExists: 'Er bestaat al een bestand met die naam',
    errRenameFailed: 'Naam wijzigen mislukt',
    errPdfSaveAsFailed: 'PDF-kopie kon niet worden opgeslagen',
    errNewTabFailed: 'Kan het nieuwe document niet maken',
    errDuplicateFailed: 'Kan het bestand niet dupliceren',
    errUnsupportedExt: '.{ext}-bestanden worden niet ondersteund',
    copySuffix: 'kopie',
    menuHelp: 'Help',
    menuUserGuide: 'Gebruikershandleiding',
    thirdPartyNotices: 'Kennisgevingen over software van derden',
    menuExportDocx: 'Exporteren als Word…',
    btnCancel: 'Annuleren',
    pdfDocxFailedMsg: 'Exporteren als Word mislukt',
    pdfConvertFailedMsg: 'Exporteren als Markdown / HTML mislukt',
    pdfDocxBusyMsg: 'Er is al een Word-export bezig. Wacht tot deze is voltooid.',
    menuExportPptx: 'Exporteren als PowerPoint…',
    pdfPptxFailedMsg: 'Exporteren als PowerPoint mislukt',
    pdfPptxBusyMsg: 'Er is al een export bezig. Wacht tot deze is voltooid.',
    pdfPptxLocalScannedDetail:
      'Elke pagina is als afbeelding geëxporteerd; de tekst op de dia’s is niet bewerkbaar.',
    menuExportXlsx: 'Exporteren als Excel…',
    pdfXlsxFailedMsg: 'Exporteren als Excel mislukt',
    pdfXlsxBusyMsg: 'Er is al een export bezig. Wacht tot deze is voltooid.',
    pdfXlsxLocalScannedDetail:
      "Gescande pagina's kunnen niet naar cellen worden omgezet; het werkblad van elke pagina bevat een meldingsrij.",
    pdfXlsxLocalSkippedMsg: "Sommige pagina's zijn niet naar cellen omgezet",
    pdfXlsxLocalSkippedDetail:
      "Pagina's {pages} konden niet naar cellen worden omgezet; hun werkbladen bevatten een meldingsrij.",
    pdfDocxLocalScannedMsg: 'Gescand document gedetecteerd',
    pdfMdLocalMissingMsg: 'Een deel van de inhoud ontbreekt in de Markdown',
    pdfMdLocalScannedDetail:
      'Er is geen bewerkbare tekst herkend, dus het Markdown-bestand bevat geen bruikbare inhoud.',
    pdfMdLocalDroppedDetail:
      "Pagina('s) {pages} konden niet betrouwbaar worden gereconstrueerd; Markdown kan geen afbeeldingen bevatten, dus hun inhoud ontbreekt.",
    pdfDocxLocalScannedDetail:
      "De pagina's zijn als afbeeldingen geëxporteerd om hun uiterlijk te behouden. Er kon geen bewerkbare tekst worden herkend.",
    pdfDocxLocalDegradedMsg: "Sommige pagina's zijn als afbeeldingen geëxporteerd",
    pdfDocxLocalDegradedDetail:
      "Pagina's {pages} konden niet betrouwbaar worden gereconstrueerd en zijn als paginagrote afbeeldingen geëxporteerd.",
    pdfDocxLocalOcrMsg: 'Gescande pagina’s omgezet naar bewerkbare tekst',
    pdfDocxLocalOcrDetail:
      'Pagina(’s) {pages} waren scans; de tekst is hersteld met lokale OCR. Controleer het resultaat.',
    pdfDocxLocalEncryptedDetail:
      'Deze PDF is versleuteld en kon niet worden geopend zonder het juiste wachtwoord.',
    pdfDocxLocalUnsupportedEncDetail:
      'Deze PDF gebruikt certificaatgebaseerde of anderszins niet-ondersteunde versleuteling en kan niet worden geconverteerd.',
    pdfPwdTitle: 'Wachtwoord invoeren',
    pdfPwdPrompt: 'Deze PDF is versleuteld. Voer het wachtwoord in om te openen.',
    pdfPwdRetryPrompt: 'Onjuist wachtwoord. Probeer het opnieuw.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Wachtwoord controleren…',
    pdfPwdLabel: 'Wachtwoord',
    pdfPwdPlaceholder: 'Voer het openingswachtwoord in',
    pdfPwdShow: 'Wachtwoord tonen',
    pdfPwdHide: 'Wachtwoord verbergen',
    pdfDocxLocalCorruptDetail:
      'Het bestand is beschadigd of geen geldige PDF en kan niet worden geconverteerd.',
    dlgPickSaveDir: 'Standaard opslaglocatie kiezen',
    errSaveDirUnusable:
      'De geselecteerde map is niet beschrijfbaar en kan niet als standaard opslaglocatie worden gebruikt',
  },
  ms: {
    menuTabSave: 'Simpan',
    menuTabVersions: 'Sejarah Versi',
    menuTabSaveAs: 'Simpan sebagai…',
    menuTabPrint: 'Cetak…',
    menuTabRename: 'Namakan semula',
    menuTabDuplicate: 'Duplikasi (salin fail yang disimpan)',
    menuTabSplitBeside: 'Pisahkan bersebelahan',
    menuTabCopyPath: 'Salin laluan',
    menuTabCopyName: 'Salin nama fail',
    menuTabReveal: 'Tunjukkan dalam folder',
    menuTabOpenDefault: 'Buka dengan aplikasi lalai',
    menuTabMoveLeft: 'Alih ke kiri',
    menuTabMoveRight: 'Alih ke kanan',
    menuTabCloseOthers: 'Tutup tab lain',
    menuTabCloseRight: 'Tutup tab di sebelah kanan',
    menuTabCloseAll: 'Tutup semua tab',
    menuTabReopen: 'Buka semula tab yang ditutup',
    menuTabsNotShown: 'Tab yang tidak dipaparkan',
    menuTabPin: 'Semat tab (kekal dimuat)',
    menuTabUnpin: 'Nyahsemat tab',
    dlgAddFolderRoot: 'Tambah Folder ke Laman Utama',
    watchdogTitle: 'Dokumen menggunakan terlalu banyak sumber',
    watchdogBody:
      '"{title}" telah menggunakan banyak memori atau CPU selama beberapa minit ({memory} MB, CPU {cpu}%). Anda boleh terus menunggu atau menutup dokumen ini (perubahan yang belum disimpan akan ditanya dahulu). Diagnostik telah direkodkan.',
    watchdogWait: 'Terus Menunggu',
    watchdogClose: 'Tutup Dokumen',
    watchdogIgnore: 'Jangan ingatkan lagi',
    watchdogSharedTitle: 'Dokumen menggunakan terlalu banyak sumber',
    watchdogSharedBody:
      '{count} dokumen yang terbuka berkongsi satu penyampai, yang telah menggunakan banyak memori atau CPU selama beberapa minit (jumlah {memory} MB, CPU {cpu}%). Anda boleh terus menunggu atau menutup mana-mana satu daripadanya (perubahan yang belum disimpan akan ditanya dahulu). Diagnostik telah direkodkan.',
    watchdogCloseNamed: 'Tutup "{title}"',
    rendererGoneTitle: 'Dokumen berhenti tanpa diduga',
    rendererGoneBody:
      '“{title}” tertutup tanpa diduga ({reason}). Dokumen yang sangat besar mungkin memerlukan lebih banyak memori daripada yang kosong pada komputer ini. Buka semula untuk mencuba lagi, atau tutupnya. Diagnostik telah direkodkan.',
    rendererGoneTaskLimit:
      '“{title}” tertutup tanpa diduga ({reason}). Sistem enggan memulakan bebenang baharu untuk GenOffice kerana had {limit} tugas telah dicapai. Had ini ditetapkan oleh sistem atau oleh atur cara yang melancarkan GenOffice (cgroup pids.max / systemd TasksMax); komputer tidak kekurangan memori. Membuka semula akan gagal lagi sehingga had dinaikkan atau dokumen lain ditutup. Diagnostik telah direkodkan.',
    rendererGoneReopen: 'Buka Semula',
    errFolderRootUnusable: 'Folder yang dipilih tidak dapat dibaca',
    menuFile: 'Fail',
    menuSectionNew: 'Baharu',
    menuOpenInNewWindow: 'Buka dalam Tetingkap Baharu',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'Hamparan tanpa tajuk',
    untitledDoc: 'Dokumen tanpa tajuk',
    untitledDeck: 'Persembahan tanpa tajuk',
    untitledMarkdown: 'Markdown tanpa tajuk',
    untitledHtml: 'HTML tanpa tajuk',
    untitledWhiteboard: 'Papan putih tanpa tajuk',
    untitledPdf: 'PDF tanpa tajuk',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'Eksport sebagai PDF…',
    menuExportImages: 'Eksport sebagai imej…',
    menuExportHtml: 'Eksport sebagai HTML fail tunggal…',
    menuOpenInDocs: 'Tukar dan buka dalam Docs',
    menuPrint: 'Cetak…',
    menuOpen: 'Buka…',
    menuSave: 'Simpan',
    menuSaveAs: 'Simpan Sebagai…',
    menuClose: 'Tutup',
    menuEdit: 'Edit',
    menuView: 'Lihat',
    menuUiZoomIn: 'Besarkan Antara Muka',
    menuUiZoomOut: 'Kecilkan Antara Muka',
    menuUiZoomReset: 'Set semula Skala Antara Muka kepada 100%',
    menuWindow: 'Tetingkap',
    menuHome: 'Laman Utama',
    backToHome: 'Kembali ke Laman Utama',
    dlgOpenTitle: 'Buka Fail',
    filterSupported: 'Fail yang Disokong',
    filterWord: 'Dokumen Word',
    filterExcel: 'Buku Kerja Excel',
    filterPpt: 'Persembahan PowerPoint',
    filterMarkdown: 'Fail teks (Markdown, TXT, JSON)',
    filterHtml: 'Dokumen HTML',
    filterWhiteboard: 'Dokumen papan putih',
    filterVisio: 'Lukisan Visio',
    filterPdf: 'Dokumen PDF',
    errBadArgs: 'Argumen tidak sah',
    errBadName: 'Nama fail tidak sah',
    errBadExtension: 'Sambungan itu tidak disokong dan fail tidak akan dibuka',
    errMissing: 'Fail tidak ditemui',
    errExists: 'Fail dengan nama yang sama sudah wujud',
    errRenameFailed: 'Gagal menamakan semula',
    errPdfSaveAsFailed: 'Gagal menyimpan salinan PDF',
    errNewTabFailed: 'Gagal mencipta dokumen baharu',
    errDuplicateFailed: 'Tidak dapat menduplikasi fail',
    errUnsupportedExt: 'fail .{ext} tidak disokong',
    copySuffix: 'salinan',
    menuHelp: 'Bantuan',
    menuUserGuide: 'Panduan Pengguna',
    thirdPartyNotices: 'Notis Perisian Pihak Ketiga',
    menuExportDocx: 'Eksport sebagai Word…',
    btnCancel: 'Batal',
    pdfDocxFailedMsg: 'Gagal mengeksport sebagai Word',
    pdfConvertFailedMsg: 'Gagal mengeksport sebagai Markdown / HTML',
    pdfDocxBusyMsg: 'Eksport ke Word sedang dijalankan. Sila tunggu sehingga selesai.',
    menuExportPptx: 'Eksport sebagai PowerPoint…',
    pdfPptxFailedMsg: 'Eksport sebagai PowerPoint gagal',
    pdfPptxBusyMsg: 'Eksport sedang berjalan. Sila tunggu sehingga selesai.',
    pdfPptxLocalScannedDetail:
      'Setiap halaman dieksport sebagai imej; teks pada slaid tidak boleh diedit.',
    menuExportXlsx: 'Eksport sebagai Excel…',
    pdfXlsxFailedMsg: 'Eksport sebagai Excel gagal',
    pdfXlsxBusyMsg: 'Eksport sedang berjalan. Sila tunggu sehingga selesai.',
    pdfXlsxLocalScannedDetail:
      'Halaman imbasan tidak boleh ditukar kepada sel; helaian setiap halaman mengandungi baris makluman.',
    pdfXlsxLocalSkippedMsg: 'Sesetengah halaman tidak ditukar kepada sel',
    pdfXlsxLocalSkippedDetail:
      'Halaman {pages} tidak dapat ditukar kepada sel; helaiannya mengandungi baris makluman.',
    pdfDocxLocalScannedMsg: 'Dokumen imbasan dikesan',
    pdfMdLocalMissingMsg: 'Sebahagian kandungan tiada dalam Markdown',
    pdfMdLocalScannedDetail:
      'Tiada teks boleh edit yang dapat dikenal pasti, jadi fail Markdown tidak mempunyai kandungan yang boleh digunakan.',
    pdfMdLocalDroppedDetail:
      'Halaman {pages} tidak dapat dibina semula dengan boleh dipercayai; Markdown tidak boleh memuatkan imej, jadi kandungannya tiada.',
    pdfDocxLocalScannedDetail:
      'Halaman dieksport sebagai imej untuk mengekalkan rupanya. Tiada teks boleh edit yang dapat dikenali.',
    pdfDocxLocalDegradedMsg: 'Sesetengah halaman dieksport sebagai imej',
    pdfDocxLocalDegradedDetail:
      'Halaman {pages} tidak dapat dibina semula dengan pasti dan telah dieksport sebagai imej halaman penuh.',
    pdfDocxLocalOcrMsg: 'Halaman imbasan ditukar kepada teks boleh edit',
    pdfDocxLocalOcrDetail:
      'Halaman {pages} ialah imbasan; teksnya dipulihkan dengan OCR setempat. Sila semak hasilnya.',
    pdfDocxLocalEncryptedDetail:
      'PDF ini disulitkan dan tidak dapat dibuka tanpa kata laluan yang betul.',
    pdfDocxLocalUnsupportedEncDetail:
      'PDF ini menggunakan penyulitan berasaskan sijil atau penyulitan yang tidak disokong dan tidak boleh ditukar.',
    pdfPwdTitle: 'Masukkan Kata Laluan',
    pdfPwdPrompt: 'PDF ini disulitkan. Masukkan kata laluan untuk membukanya.',
    pdfPwdRetryPrompt: 'Kata laluan salah. Sila cuba lagi.',
    pdfPwdOk: 'OK',
    pdfPwdVerifying: 'Mengesahkan kata laluan…',
    pdfPwdLabel: 'Kata laluan',
    pdfPwdPlaceholder: 'Masukkan kata laluan buka',
    pdfPwdShow: 'Tunjukkan kata laluan',
    pdfPwdHide: 'Sembunyikan kata laluan',
    pdfDocxLocalCorruptDetail: 'Fail rosak atau bukan PDF yang sah dan tidak dapat ditukar.',
    dlgPickSaveDir: 'Pilih Lokasi Simpanan Lalai',
    errSaveDirUnusable:
      'Folder yang dipilih tidak boleh ditulis dan tidak dapat digunakan sebagai lokasi simpanan lalai',
  },
  he: {
    menuTabSave: 'שמירה',
    menuTabVersions: 'היסטוריית גרסאות',
    menuTabSaveAs: 'שמירה בשם…',
    menuTabPrint: 'הדפסה…',
    menuTabRename: 'שינוי שם',
    menuTabDuplicate: 'שכפול (העתקת הקובץ השמור)',
    menuTabSplitBeside: 'פיצול זה לצד זה',
    menuTabCopyPath: 'העתקת נתיב',
    menuTabCopyName: 'העתקת שם קובץ',
    menuTabReveal: 'הצגה בתיקייה',
    menuTabOpenDefault: 'פתיחה ביישום ברירת המחדל',
    menuTabMoveLeft: 'העברה שמאלה',
    menuTabMoveRight: 'העברה ימינה',
    menuTabCloseOthers: 'סגירת הכרטיסיות האחרות',
    menuTabCloseRight: 'סגירת הכרטיסיות מימין',
    menuTabCloseAll: 'סגירת כל הכרטיסיות',
    menuTabReopen: 'פתיחה מחדש של הכרטיסייה שנסגרה',
    menuTabsNotShown: 'כרטיסיות שאינן מוצגות',
    menuTabPin: 'הצמד כרטיסייה (השאר טעונה)',
    menuTabUnpin: 'בטל הצמדת כרטיסייה',
    dlgAddFolderRoot: 'הוספת תיקייה לדף הבית',
    watchdogTitle: 'המסמך צורך יותר מדי משאבים',
    watchdogBody:
      '"{title}" משתמש בהרבה זיכרון או מעבד כבר כמה דקות (זיכרון {memory} MB, מעבד {cpu}%). אפשר להמשיך לחכות או לסגור את המסמך (אם יש שינויים שלא נשמרו, תתבקשו לשמור קודם). נתוני האבחון נרשמו.',
    watchdogWait: 'להמשיך לחכות',
    watchdogClose: 'סגירת המסמך',
    watchdogIgnore: 'לא להזכיר שוב',
    watchdogSharedTitle: 'מסמכים צורכים יותר מדי משאבים',
    watchdogSharedBody:
      '{count} מסמכים פתוחים חולקים אותו מרנדר, שמשתמש בהרבה זיכרון או מעבד כבר כמה דקות (בסך הכול {memory} MB, מעבד {cpu}%). אפשר להמשיך לחכות או לסגור כל אחד מהם (אם יש שינויים שלא נשמרו, תתבקשו לשמור קודם). נתוני האבחון נרשמו.',
    watchdogCloseNamed: 'סגירת "{title}"',
    rendererGoneTitle: 'מסמך נעצר באופן בלתי צפוי',
    rendererGoneBody:
      '‏„{title}” נסגר באופן בלתי צפוי ({reason}). מסמך גדול מאוד עשוי לדרוש יותר זיכרון ממה שפנוי במחשב זה. פתחו אותו מחדש כדי לנסות שוב, או סגרו אותו. פרטי האבחון נרשמו.',
    rendererGoneTaskLimit:
      '‏„{title}” נסגר באופן בלתי צפוי ({reason}). המערכת סירבה להפעיל תהליכונים חדשים עבור GenOffice מפני שהושגה מגבלת המשימות של {limit}. את המגבלה הזו קובעת המערכת או התוכנית שהפעילה את GenOffice (cgroup pids.max / systemd TasksMax); לא חסר זיכרון במחשב. פתיחה מחדש תיכשל שוב עד שהמגבלה תועלה או שמסמכים אחרים ייסגרו. פרטי האבחון נרשמו.',
    rendererGoneReopen: 'פתיחה מחדש',
    errFolderRootUnusable: 'לא ניתן לקרוא את התיקייה שנבחרה',
    menuFile: 'קובץ',
    menuSectionNew: 'חדש',
    menuOpenInNewWindow: 'פתח בחלון חדש',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'גיליון אלקטרוני ללא שם',
    untitledDoc: 'מסמך ללא שם',
    untitledDeck: 'מצגת ללא שם',
    untitledMarkdown: 'Markdown ללא שם',
    untitledHtml: 'HTML ללא שם',
    untitledWhiteboard: 'לוח ללא שם',
    untitledPdf: 'PDF ללא שם',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'ייצוא כ-PDF…',
    menuExportImages: 'ייצוא כתמונות…',
    menuExportHtml: 'ייצוא כ-HTML בקובץ יחיד…',
    menuOpenInDocs: 'המרה ופתיחה ב-Docs',
    menuPrint: 'הדפסה…',
    menuOpen: 'פתיחה…',
    menuSave: 'שמירה',
    menuSaveAs: 'שמירה בשם…',
    menuClose: 'סגירה',
    menuEdit: 'עריכה',
    menuView: 'תצוגה',
    menuUiZoomIn: 'הגדלת ממשק',
    menuUiZoomOut: 'הקטנת ממשק',
    menuUiZoomReset: 'איפוס מקנה המידה של הממשק ל־100%',
    menuWindow: 'חלון',
    menuHome: 'דף הבית',
    backToHome: 'חזרה לדף הבית',
    dlgOpenTitle: 'פתיחת קובץ',
    filterSupported: 'קבצים נתמכים',
    filterWord: 'מסמכי Word',
    filterExcel: 'חוברות עבודה של Excel',
    filterPpt: 'מצגות PowerPoint',
    filterMarkdown: 'קובצי טקסט (Markdown, TXT, JSON)',
    filterHtml: 'מסמכי HTML',
    filterWhiteboard: 'מסמכי לוח',
    filterVisio: 'שרטוטי Visio',
    filterPdf: 'מסמכי PDF',
    errBadArgs: 'ארגומנטים לא חוקיים',
    errBadName: 'שם קובץ לא חוקי',
    errBadExtension: 'הסיומת אינה נתמכת והקובץ לא ייפתח יותר',
    errMissing: 'הקובץ לא נמצא',
    errExists: 'כבר קיים קובץ באותו שם',
    errRenameFailed: 'שינוי השם נכשל',
    errPdfSaveAsFailed: 'לא ניתן לשמור את עותק ה-PDF',
    errNewTabFailed: 'יצירת המסמך החדש נכשלה',
    errDuplicateFailed: 'לא ניתן לשכפל את הקובץ',
    errUnsupportedExt: 'קובצי .{ext} אינם נתמכים',
    copySuffix: 'עותק',
    menuHelp: 'עזרה',
    menuUserGuide: 'מדריך למשתמש',
    thirdPartyNotices: 'הודעות על תוכנות צד שלישי',
    menuExportDocx: 'ייצוא כ-Word…',
    btnCancel: 'ביטול',
    pdfDocxFailedMsg: 'הייצוא כ-Word נכשל',
    pdfConvertFailedMsg: 'הייצוא כ-Markdown / HTML נכשל',
    pdfDocxBusyMsg: 'ייצוא ל-Word כבר מתבצע. נא להמתין לסיומו.',
    menuExportPptx: 'ייצוא כ-PowerPoint…',
    pdfPptxFailedMsg: 'הייצוא כ-PowerPoint נכשל',
    pdfPptxBusyMsg: 'ייצוא כבר מתבצע. יש להמתין לסיומו.',
    pdfPptxLocalScannedDetail: 'כל עמוד יוצא כתמונה; הטקסט בשקופיות אינו ניתן לעריכה.',
    menuExportXlsx: 'ייצוא כ-Excel…',
    pdfXlsxFailedMsg: 'הייצוא כ-Excel נכשל',
    pdfXlsxBusyMsg: 'ייצוא כבר מתבצע. יש להמתין לסיומו.',
    pdfXlsxLocalScannedDetail:
      'עמודים סרוקים אינם ניתנים להמרה לתאים; בגיליון של כל עמוד נוספה שורת הודעה.',
    pdfXlsxLocalSkippedMsg: 'חלק מהעמודים לא הומרו לתאים',
    pdfXlsxLocalSkippedDetail:
      'לא ניתן היה להמיר את העמודים {pages} לתאים; בגיליונות שלהם נוספה שורת הודעה.',
    pdfDocxLocalScannedMsg: 'זוהה מסמך סרוק',
    pdfMdLocalMissingMsg: 'חלק מהתוכן חסר ב-Markdown',
    pdfMdLocalScannedDetail: 'לא זוהה טקסט הניתן לעריכה, ולכן בקובץ ה-Markdown אין תוכן שימושי.',
    pdfMdLocalDroppedDetail:
      'לא ניתן היה לשחזר באופן אמין את עמוד(ים) {pages}; Markdown אינו יכול להכיל תמונות, ולכן תוכנם חסר.',
    pdfDocxLocalScannedDetail:
      'העמודים יוצאו כתמונות כדי לשמר את המראה. לא ניתן היה לזהות טקסט הניתן לעריכה.',
    pdfDocxLocalDegradedMsg: 'חלק מהעמודים יוצאו כתמונות',
    pdfDocxLocalDegradedDetail:
      'לא ניתן היה לשחזר באופן אמין את עמודים {pages}, והם יוצאו כתמונות של עמוד מלא.',
    pdfDocxLocalOcrMsg: 'עמודים סרוקים הומרו לטקסט הניתן לעריכה',
    pdfDocxLocalOcrDetail:
      'עמודים {pages} היו סריקות; הטקסט שוחזר באמצעות OCR מקומי. מומלץ להגיה את התוצאה.',
    pdfDocxLocalEncryptedDetail: 'קובץ PDF זה מוצפן ולא ניתן היה לפתוח אותו ללא הסיסמה הנכונה.',
    pdfDocxLocalUnsupportedEncDetail:
      'קובץ PDF זה משתמש בהצפנה מבוססת אישורים או בהצפנה שאינה נתמכת ולא ניתן להמירו.',
    pdfPwdTitle: 'הזנת סיסמה',
    pdfPwdPrompt: 'קובץ PDF זה מוצפן. הזינו את הסיסמה כדי לפתוח אותו.',
    pdfPwdRetryPrompt: 'סיסמה שגויה. נסו שוב.',
    pdfPwdOk: 'אישור',
    pdfPwdVerifying: 'מאמת את הסיסמה…',
    pdfPwdLabel: 'סיסמה',
    pdfPwdPlaceholder: 'הזינו את סיסמת הפתיחה',
    pdfPwdShow: 'הצג סיסמה',
    pdfPwdHide: 'הסתר סיסמה',
    pdfDocxLocalCorruptDetail: 'הקובץ פגום או שאינו PDF תקין ולא ניתן להמירו.',
    dlgPickSaveDir: 'בחירת מיקום שמירה כברירת מחדל',
    errSaveDirUnusable:
      'התיקייה שנבחרה אינה ניתנת לכתיבה ולא ניתן להשתמש בה כמיקום שמירה כברירת מחדל',
  },
  hi: {
    menuTabSave: 'सहेजें',
    menuTabVersions: 'संस्करण इतिहास',
    menuTabSaveAs: 'इस रूप में सहेजें…',
    menuTabPrint: 'प्रिंट करें…',
    menuTabRename: 'नाम बदलें',
    menuTabDuplicate: 'प्रतिलिपि बनाएँ (सहेजी गई फ़ाइल की कॉपी)',
    menuTabSplitBeside: 'अगल-बगल विभाजित करें',
    menuTabCopyPath: 'पथ कॉपी करें',
    menuTabCopyName: 'फ़ाइल का नाम कॉपी करें',
    menuTabReveal: 'फ़ोल्डर में दिखाएँ',
    menuTabOpenDefault: 'डिफ़ॉल्ट ऐप से खोलें',
    menuTabMoveLeft: 'बाईं ओर ले जाएँ',
    menuTabMoveRight: 'दाईं ओर ले जाएँ',
    menuTabCloseOthers: 'अन्य टैब बंद करें',
    menuTabCloseRight: 'दाईं ओर के टैब बंद करें',
    menuTabCloseAll: 'सभी टैब बंद करें',
    menuTabReopen: 'बंद किया गया टैब फिर से खोलें',
    menuTabsNotShown: 'जो टैब नहीं दिख रहे',
    menuTabPin: 'टैब पिन करें (लोड रखें)',
    menuTabUnpin: 'टैब अनपिन करें',
    dlgAddFolderRoot: 'होम में फ़ोल्डर जोड़ें',
    watchdogTitle: 'दस्तावेज़ बहुत अधिक संसाधन ले रहा है',
    watchdogBody:
      '"{title}" कई मिनटों से बहुत अधिक मेमोरी या CPU इस्तेमाल कर रहा है (मेमोरी {memory} MB, CPU {cpu}%)। आप इंतज़ार जारी रख सकते हैं या यह दस्तावेज़ बंद कर सकते हैं (बिना सहेजे बदलाव होने पर पहले सहेजने के लिए पूछा जाएगा)। निदान जानकारी दर्ज कर ली गई है।',
    watchdogWait: 'इंतज़ार जारी रखें',
    watchdogClose: 'दस्तावेज़ बंद करें',
    watchdogIgnore: 'दोबारा याद न दिलाएँ',
    watchdogSharedTitle: 'कई दस्तावेज़ बहुत अधिक संसाधन ले रहे हैं',
    watchdogSharedBody:
      'खुले हुए {count} दस्तावेज़ एक ही रेंडरर साझा करते हैं, जो कई मिनटों से बहुत अधिक मेमोरी या CPU इस्तेमाल कर रहा है (कुल मेमोरी {memory} MB, CPU {cpu}%)। आप इंतज़ार जारी रख सकते हैं या इनमें से कोई भी दस्तावेज़ बंद कर सकते हैं (बिना सहेजे बदलाव होने पर पहले सहेजने के लिए पूछा जाएगा)। निदान जानकारी दर्ज कर ली गई है।',
    watchdogCloseNamed: '"{title}" बंद करें',
    rendererGoneTitle: 'दस्तावेज़ अचानक रुक गया',
    rendererGoneBody:
      '“{title}” अचानक बंद हो गया ({reason})। बहुत बड़े दस्तावेज़ को इस कंप्यूटर में खाली मेमोरी से अधिक मेमोरी चाहिए हो सकती है। फिर से कोशिश करने के लिए इसे दोबारा खोलें, या बंद करें। निदान जानकारी दर्ज कर ली गई है।',
    rendererGoneTaskLimit:
      '“{title}” अचानक बंद हो गया ({reason})। सिस्टम ने GenOffice के लिए नए थ्रेड शुरू करने से मना कर दिया, क्योंकि {limit} कार्यों की सीमा पूरी हो गई थी। यह सीमा सिस्टम या GenOffice को शुरू करने वाले प्रोग्राम ने तय की है (cgroup pids.max / systemd TasksMax); कंप्यूटर में मेमोरी की कमी नहीं है। जब तक सीमा बढ़ाई नहीं जाती या दूसरे दस्तावेज़ बंद नहीं किए जाते, दोबारा खोलना फिर विफल होगा। निदान जानकारी दर्ज कर ली गई है।',
    rendererGoneReopen: 'फिर से खोलें',
    errFolderRootUnusable: 'चयनित फ़ोल्डर पढ़ा नहीं जा सका',
    menuFile: 'फ़ाइल',
    menuSectionNew: 'नया',
    menuOpenInNewWindow: 'नई विंडो में खोलें',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: 'शीर्षकहीन स्प्रेडशीट',
    untitledDoc: 'बिना शीर्षक दस्तावेज़',
    untitledDeck: 'बिना शीर्षक प्रस्तुति',
    untitledMarkdown: 'अनाम Markdown',
    untitledHtml: 'अनाम HTML',
    untitledWhiteboard: 'अनाम व्हाइटबोर्ड',
    untitledPdf: 'अनाम PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: 'PDF के रूप में निर्यात…',
    menuExportImages: 'छवियों के रूप में निर्यात…',
    menuExportHtml: 'एकल-फ़ाइल HTML के रूप में निर्यात…',
    menuOpenInDocs: 'Docs में बदलें और खोलें',
    menuPrint: 'प्रिंट करें…',
    menuOpen: 'खोलें…',
    menuSave: 'सहेजें',
    menuSaveAs: 'इस रूप में सहेजें…',
    menuClose: 'बंद करें',
    menuEdit: 'संपादन',
    menuView: 'दृश्य',
    menuUiZoomIn: 'इंटरफ़ेस बड़ा करें',
    menuUiZoomOut: 'इंटरफ़ेस छोटा करें',
    menuUiZoomReset: 'इंटरफ़ेस स्केल को 100% पर रीसेट करें',
    menuWindow: 'विंडो',
    menuHome: 'होम',
    backToHome: 'होम पर वापस जाएँ',
    dlgOpenTitle: 'फ़ाइल खोलें',
    filterSupported: 'समर्थित फ़ाइलें',
    filterWord: 'Word दस्तावेज़',
    filterExcel: 'Excel वर्कबुक',
    filterPpt: 'PowerPoint प्रस्तुतियाँ',
    filterMarkdown: 'पाठ फ़ाइलें (Markdown, TXT, JSON)',
    filterHtml: 'HTML दस्तावेज़',
    filterWhiteboard: 'व्हाइटबोर्ड दस्तावेज़',
    filterVisio: 'Visio ड्रॉइंग',
    filterPdf: 'PDF दस्तावेज़',
    errBadArgs: 'अमान्य आर्ग्युमेंट',
    errBadName: 'अमान्य फ़ाइल नाम',
    errBadExtension: 'वह एक्सटेंशन समर्थित नहीं है और फ़ाइल फिर नहीं खुलेगी',
    errMissing: 'फ़ाइल नहीं मिली',
    errExists: 'इस नाम की फ़ाइल पहले से मौजूद है',
    errRenameFailed: 'नाम बदलने में विफल',
    errPdfSaveAsFailed: 'PDF की प्रति सहेजी नहीं जा सकी',
    errNewTabFailed: 'नया दस्तावेज़ बनाने में विफल',
    errDuplicateFailed: 'फ़ाइल की प्रतिलिपि नहीं बनाई जा सकी',
    errUnsupportedExt: '.{ext} फ़ाइलें समर्थित नहीं हैं',
    copySuffix: 'प्रतिलिपि',
    menuHelp: 'सहायता',
    menuUserGuide: 'उपयोगकर्ता गाइड',
    thirdPartyNotices: 'तृतीय-पक्ष सॉफ़्टवेयर सूचनाएँ',
    menuExportDocx: 'Word के रूप में निर्यात करें…',
    btnCancel: 'रद्द करें',
    pdfDocxFailedMsg: 'Word के रूप में निर्यात विफल रहा',
    pdfConvertFailedMsg: 'Markdown / HTML के रूप में निर्यात विफल रहा',
    pdfDocxBusyMsg: 'Word के रूप में निर्यात पहले से चल रहा है। कृपया पूरा होने तक प्रतीक्षा करें।',
    menuExportPptx: 'PowerPoint के रूप में निर्यात करें…',
    pdfPptxFailedMsg: 'PowerPoint के रूप में निर्यात विफल रहा',
    pdfPptxBusyMsg: 'एक निर्यात पहले से चल रहा है। कृपया उसके पूरा होने की प्रतीक्षा करें।',
    pdfPptxLocalScannedDetail:
      'प्रत्येक पृष्ठ छवि के रूप में निर्यात किया गया; स्लाइड का टेक्स्ट संपादन योग्य नहीं है।',
    menuExportXlsx: 'Excel के रूप में निर्यात करें…',
    pdfXlsxFailedMsg: 'Excel के रूप में निर्यात विफल रहा',
    pdfXlsxBusyMsg: 'एक निर्यात पहले से चल रहा है। कृपया उसके पूरा होने की प्रतीक्षा करें।',
    pdfXlsxLocalScannedDetail:
      'स्कैन किए गए पेज सेल में परिवर्तित नहीं किए जा सकते; प्रत्येक पेज की वर्कशीट में एक सूचना पंक्ति जोड़ी गई है।',
    pdfXlsxLocalSkippedMsg: 'कुछ पेज सेल में परिवर्तित नहीं हुए',
    pdfXlsxLocalSkippedDetail:
      'पेज {pages} सेल में परिवर्तित नहीं किए जा सके; उनकी वर्कशीट में एक सूचना पंक्ति जोड़ी गई है।',
    pdfDocxLocalScannedMsg: 'स्कैन किया गया दस्तावेज़ मिला',
    pdfMdLocalMissingMsg: 'Markdown में कुछ सामग्री गायब है',
    pdfMdLocalScannedDetail:
      'कोई संपादन योग्य पाठ पहचाना नहीं जा सका, इसलिए Markdown फ़ाइल में उपयोगी सामग्री नहीं है।',
    pdfMdLocalDroppedDetail:
      'पृष्ठ {pages} को विश्वसनीय रूप से पुनर्निर्मित नहीं किया जा सका; Markdown में छवियाँ नहीं रखी जा सकतीं, इसलिए उनकी सामग्री गायब है।',
    pdfDocxLocalScannedDetail:
      'पृष्ठों का स्वरूप बनाए रखने के लिए उन्हें छवियों के रूप में निर्यात किया गया। संपादन योग्य टेक्स्ट को पहचाना नहीं जा सका।',
    pdfDocxLocalDegradedMsg: 'कुछ पृष्ठ छवियों के रूप में निर्यात किए गए',
    pdfDocxLocalDegradedDetail:
      'पृष्ठ {pages} का लेआउट विश्वसनीय रूप से पुनर्निर्मित नहीं हो सका, इसलिए उन्हें पूर्ण-पृष्ठ छवियों के रूप में निर्यात किया गया।',
    pdfDocxLocalOcrMsg: 'स्कैन किए गए पृष्ठ संपादन योग्य टेक्स्ट में बदले गए',
    pdfDocxLocalOcrDetail:
      'पृष्ठ {pages} स्कैन थे; स्थानीय OCR से टेक्स्ट पुनर्प्राप्त किया गया। कृपया परिणाम जाँचें।',
    pdfDocxLocalEncryptedDetail:
      'यह PDF एन्क्रिप्टेड है और सही पासवर्ड के बिना इसे खोला नहीं जा सका।',
    pdfDocxLocalUnsupportedEncDetail:
      'यह PDF प्रमाणपत्र-आधारित या असमर्थित एन्क्रिप्शन का उपयोग करता है और इसे परिवर्तित नहीं किया जा सकता।',
    pdfPwdTitle: 'पासवर्ड दर्ज करें',
    pdfPwdPrompt: 'यह PDF एन्क्रिप्टेड है। खोलने के लिए पासवर्ड दर्ज करें।',
    pdfPwdRetryPrompt: 'पासवर्ड गलत है। कृपया फिर से प्रयास करें।',
    pdfPwdOk: 'ठीक है',
    pdfPwdVerifying: 'पासवर्ड सत्यापित किया जा रहा है…',
    pdfPwdLabel: 'पासवर्ड',
    pdfPwdPlaceholder: 'खोलने का पासवर्ड दर्ज करें',
    pdfPwdShow: 'पासवर्ड दिखाएँ',
    pdfPwdHide: 'पासवर्ड छिपाएँ',
    pdfDocxLocalCorruptDetail:
      'फ़ाइल क्षतिग्रस्त है या मान्य PDF नहीं है, इसलिए रूपांतरण नहीं हो सकता।',
    dlgPickSaveDir: 'डिफ़ॉल्ट सहेजने का स्थान चुनें',
    errSaveDirUnusable:
      'चयनित फ़ोल्डर में लिखा नहीं जा सकता, इसलिए इसे डिफ़ॉल्ट सहेजने के स्थान के रूप में उपयोग नहीं किया जा सकता',
  },
  'zh-TW': {
    menuTabSave: '儲存',
    menuTabVersions: '版本記錄',
    menuTabSaveAs: '另存新檔…',
    menuTabPrint: '列印…',
    menuTabRename: '重新命名',
    menuTabDuplicate: '建立複本（複製已儲存的檔案）',
    menuTabSplitBeside: '並排顯示',
    menuTabCopyPath: '複製路徑',
    menuTabCopyName: '複製檔案名稱',
    menuTabReveal: '在資料夾中顯示',
    menuTabOpenDefault: '使用預設應用程式開啟',
    menuTabMoveLeft: '向左移動',
    menuTabMoveRight: '向右移動',
    menuTabCloseOthers: '關閉其他分頁',
    menuTabCloseRight: '關閉右側分頁',
    menuTabCloseAll: '關閉所有分頁',
    menuTabReopen: '重新開啟已關閉的分頁',
    menuTabsNotShown: '未顯示的分頁',
    menuTabPin: '釘選標籤頁（不休眠）',
    menuTabUnpin: '取消釘選標籤頁',
    dlgAddFolderRoot: '將資料夾加入首頁',
    watchdogTitle: '文件佔用資源過高',
    watchdogBody:
      '「{title}」已持續數分鐘佔用大量記憶體或 CPU（記憶體 {memory} MB，CPU {cpu}%）。可以繼續等待，或關閉這個文件（有未儲存的變更會先詢問是否儲存）。診斷資訊已記錄。', // public-hygiene: allow
    watchdogWait: '繼續等待',
    watchdogClose: '關閉文件',
    watchdogIgnore: '本次不再提醒',
    watchdogSharedTitle: '多個文件佔用資源過高',
    watchdogSharedBody:
      '{count} 個文件共用同一個渲染程序，已持續數分鐘佔用大量記憶體或 CPU（合計記憶體 {memory} MB，CPU {cpu}%）。可以繼續等待，或關閉其中任意一個（有未儲存的變更會先詢問是否儲存）。診斷資訊已記錄。', // public-hygiene: allow
    watchdogCloseNamed: '關閉「{title}」',
    rendererGoneTitle: '文件意外停止',
    rendererGoneBody:
      '「{title}」意外關閉（{reason}）。非常大的文件可能需要比這台電腦剩餘更多的記憶體。可以重新開啟再試，或關閉它。診斷資訊已記錄。', // public-hygiene: allow
    rendererGoneTaskLimit:
      '「{title}」意外關閉（{reason}）。系統拒絕為 GenOffice 啟動新的執行緒，因為已達到工作數上限 {limit}。這個上限由系統或啟動 GenOffice 的程式設定（cgroup pids.max / systemd TasksMax），並不是記憶體不足。在調高上限或關閉其他文件之前，重新開啟仍會失敗。診斷資訊已記錄。', // public-hygiene: allow
    rendererGoneReopen: '重新開啟',
    errFolderRootUnusable: '無法讀取所選資料夾',
    menuFile: '檔案',
    menuSectionNew: '新增',
    menuOpenInNewWindow: '在新視窗中開啟',
    menuNewDoc: 'AI Docs',
    menuNewSheet: 'AI Sheets',
    untitledSheet: '未命名試算表',
    untitledDoc: '未命名文件',
    untitledDeck: '未命名簡報',
    untitledMarkdown: '未命名 Markdown',
    untitledHtml: '未命名 HTML',
    untitledWhiteboard: '未命名白板',
    untitledPdf: '未命名 PDF',
    menuNewSlide: 'AI Slides',
    menuNewMarkdown: 'AI Markdown',
    menuNewHtml: 'AI HTML',
    menuNewPdf: 'AI PDF',
    menuExportPdf: '匯出為 PDF…',
    menuExportImages: '匯出為圖片…',
    menuExportHtml: '匯出為單檔 HTML…',
    menuOpenInDocs: '轉換為 Docs 文件並開啟',
    menuPrint: '列印…',
    menuOpen: '開啟…',
    menuSave: '儲存',
    menuSaveAs: '另存新檔…',
    menuClose: '關閉',
    menuEdit: '編輯',
    menuView: '檢視',
    menuUiZoomIn: '放大介面',
    menuUiZoomOut: '縮小介面',
    menuUiZoomReset: '將介面縮放重設為 100%',
    menuWindow: '視窗',
    menuHome: '首頁',
    backToHome: '返回首頁',
    dlgOpenTitle: '開啟檔案',
    filterSupported: '支援的檔案',
    filterWord: 'Word 文件',
    filterExcel: 'Excel 活頁簿',
    filterPpt: 'PowerPoint 簡報',
    filterMarkdown: '文字檔 (Markdown, TXT, JSON)',
    filterHtml: 'HTML 文件',
    filterWhiteboard: '白板文件',
    filterVisio: 'Visio 繪圖',
    filterPdf: 'PDF 文件',
    errBadArgs: '參數無效',
    errBadName: '檔案名稱不合法',
    errBadExtension: '這個副檔名不受支援，改了檔案就打不開了',
    errMissing: '檔案不存在',
    errExists: '同名檔案已存在',
    errRenameFailed: '重新命名失敗',
    errPdfSaveAsFailed: '另存為 PDF 失敗',
    errNewTabFailed: '新建文件失敗',
    errDuplicateFailed: '複製檔案失敗',
    errUnsupportedExt: '暫不支援 .{ext} 類型',
    copySuffix: '副本',
    menuHelp: '說明',
    menuUserGuide: '使用手冊',
    thirdPartyNotices: '第三方軟體聲明',
    menuExportDocx: '匯出為 Word…',
    btnCancel: '取消',
    pdfDocxFailedMsg: '匯出為 Word 失敗',
    pdfConvertFailedMsg: '匯出為 Markdown / HTML 失敗',
    pdfDocxBusyMsg: '正在轉換中，請等待目前的匯出完成。',
    menuExportPptx: '匯出為 PPT…',
    pdfPptxFailedMsg: '匯出為 PPT 失敗',
    pdfPptxBusyMsg: '正在轉換中，請等待目前匯出完成。',
    pdfPptxLocalScannedDetail: '本機轉換已將各頁以圖片保真匯出，簡報中的文字無法編輯。',
    menuExportXlsx: '匯出為 Excel…',
    pdfXlsxFailedMsg: '匯出為 Excel 失敗',
    pdfXlsxBusyMsg: '正在轉換中，請等待目前匯出完成。',
    pdfXlsxLocalScannedDetail: '掃描頁無法轉換為儲存格，對應工作表中已寫入提示列。',
    pdfXlsxLocalSkippedMsg: '部分頁面未轉換為儲存格',
    pdfXlsxLocalSkippedDetail: '第 {pages} 頁無法轉換為儲存格，對應工作表中已寫入提示列。',
    pdfDocxLocalScannedMsg: '偵測到掃描文件',
    pdfMdLocalMissingMsg: 'Markdown 中缺少部分內容',
    pdfMdLocalScannedDetail: '未能辨識出可編輯的文字，Markdown 檔案沒有可用內容。',
    pdfMdLocalDroppedDetail: '第 {pages} 頁無法可靠重建，Markdown 不含圖片，該頁內容已缺失。',
    pdfDocxLocalScannedDetail: '本機轉換已將各頁以圖片方式保真匯出，未能辨識出可編輯的文字。',
    pdfDocxLocalDegradedMsg: '部分頁面已以圖片匯出',
    pdfDocxLocalDegradedDetail: '第 {pages} 頁的版面無法可靠重建，已以整頁圖片保真匯出。',
    pdfDocxLocalOcrMsg: '掃描頁已轉換為可編輯文字',
    pdfDocxLocalOcrDetail:
      '第 {pages} 頁為掃描件，已透過本機 OCR 辨識為可編輯文字，建議校對辨識結果。',
    pdfDocxLocalEncryptedDetail: '此 PDF 已加密，未提供正確的密碼，無法轉換。',
    pdfDocxLocalUnsupportedEncDetail: '該檔案使用憑證加密或不支援的加密方式，無法轉換。',
    pdfPwdTitle: '輸入密碼',
    pdfPwdPrompt: '此 PDF 已加密，請輸入開啟密碼。',
    pdfPwdRetryPrompt: '密碼不正確，請重試。',
    pdfPwdOk: '確定',
    pdfPwdVerifying: '正在驗證密碼…',
    pdfPwdLabel: '密碼',
    pdfPwdPlaceholder: '輸入開啟密碼',
    pdfPwdShow: '顯示密碼',
    pdfPwdHide: '隱藏密碼',
    pdfDocxLocalCorruptDetail: '檔案已損壞或不是有效的 PDF，無法轉換。',
    dlgPickSaveDir: '選擇預設儲存位置',
    errSaveDirUnusable: '所選資料夾無法寫入，無法作為預設儲存位置',
  },
})

const tm = (key: Parameters<typeof tMain>[1], params?: Parameters<typeof tMain>[2]) =>
  tMain(currentLang(), key, params)

// ---- the shell window + its tab manager (recreated if the user closes it on macOS) ----

let shellWindow: BrowserWindow | null = null
let tabManager: TabManager | null = null
/** the shell window's tab hover card (a click-through window of its own) */
let tabHoverCard: TabHoverCard | null = null
let boardInsertHost: InsertHost<BoardPicture> | undefined

/**
 * New file from a folder view: the click remembers the folder per kind, the
 * new-tab code consumes it right away. Sheets / PDF write their blank file
 * straight into that folder; the editors that save untitled files themselves
 * (docs, slides, markdown, html) get the folder bound to the tab that was just
 * created, and the tab's first save moves the fresh file there.
 * key: 'doc' | 'sheet' | 'slide' | 'markdown' | 'html' | 'pdf'
 */
/** folders the user excluded from recents, search and session restore (genoffice#2844) */
function excludedFolderPaths(): string[] {
  return readExcludedFolders(readAppSettings(APP_SETTINGS_PATH()))
}

/** folders the user added to the home tree beside the default save folder */
function extraFolderRoots(): string[] {
  return readExtraRoots(readAppSettings(APP_SETTINGS_PATH()), defaultSaveDir())
}

function folderRootPaths(): string[] {
  return [defaultSaveDir(), ...extraFolderRoots()]
}

function insideAnyRoot(path: string): boolean {
  return folderRootPaths().some((root) => isInsideRoot(root, path))
}

/** Whether the home UI can legitimately be showing this path: the folder
 *  tree's roots (save folder + added roots) plus the exact recent and starred
 *  files, which may live anywhere. The reveal channel opens Finder at the
 *  path a renderer names, so it stays limited to that set. */
function isRevealablePath(path: string): boolean {
  if (insideAnyRoot(path)) return true
  const key = resolve(path)
  return [...readRecentFiles(), ...readStarredFiles()].some((p) => resolve(p) === key)
}

/** Wiki links resolve beside the document that holds them, and a wiki note
 *  commonly opens a sibling — or a note in a subfolder ([[sub/Note]]) — the
 *  user never opened alone. A directory the user has a document open in,
 *  including its subdirectories, therefore counts as revealed for the open
 *  channel: still the user's own active workspace, not the disk. A document
 *  in a detached window counts the same. */
function isBesideOpenDocument(path: string): boolean {
  const resolved = resolve(path)
  const openPaths = [...(tabManager?.openFilePaths() ?? []), ...detachedFilePaths()]
  return openPaths.some((open) => isBesideDocument(open, resolved))
}

function isAnyRoot(path: string): boolean {
  const key = resolve(path)
  return folderRootPaths().some((root) => resolve(root) === key)
}

const pendingNewFileDir = new Map<string, { dir: string; setAt: number }>()
/** folder bound to a freshly created editor tab, keyed by its webContents id; consumed by the first save */
const pendingDirByWc = new Map<number, { dir: string; setAt: number }>()
/** a pending folder only applies to a file created within this window after the click */
const PENDING_DIR_TTL_MS = 30 * 60 * 1000

function rememberPendingDir(kind: string, opts?: NewFileOpts): void {
  const dir = opts?.dir
  if (!dir || resolve(dir) === resolve(defaultSaveDir()) || !insideAnyRoot(dir)) {
    pendingNewFileDir.delete(kind)
    return
  }
  pendingNewFileDir.set(kind, { dir, setAt: Date.now() })
}

/** the folder remembered for this kind, consumed; null when none, expired or gone */
function takePendingDir(kind: string): { dir: string; setAt: number } | null {
  const pending = pendingNewFileDir.get(kind)
  pendingNewFileDir.delete(kind)
  if (!pending) return null
  if (Date.now() - pending.setAt > PENDING_DIR_TTL_MS) return null
  return existsSync(pending.dir) ? pending : null
}

/** where a shell-created blank file (sheet, pdf) lands: the remembered folder, else the root */
function newFileDir(kind: string): string {
  return takePendingDir(kind)?.dir ?? defaultSaveDir()
}

/** hand the remembered folder to the tab that was just opened for it */
function bindPendingDir(kind: string, tabId: string | undefined): void {
  const pending = takePendingDir(kind)
  const wc = tabId ? tabManager?.webContentsForTab(tabId) : undefined
  if (pending && wc) pendingDirByWc.set(wc.id, pending)
}

/**
 * A tab's file first hit disk (silent first save, Save As, or an open): if a
 * folder is bound to that tab and the file is a fresh one in the root, move
 * it there. A pre-existing file opened in the tab never qualifies: its birth
 * time (or, where the filesystem reports none, its mtime) predates the click.
 */
function applyPendingDir(wcId: number, filePath: string): string {
  const pending = pendingDirByWc.get(wcId)
  if (!pending) return filePath
  if (Date.now() - pending.setAt > PENDING_DIR_TTL_MS) {
    pendingDirByWc.delete(wcId)
    return filePath
  }
  if (resolve(dirname(filePath)) !== resolve(defaultSaveDir())) return filePath
  try {
    const stat = statSync(filePath)
    const born = stat.birthtimeMs || stat.mtimeMs
    if (born < pending.setAt - 2000) return filePath
  } catch {
    return filePath
  }
  pendingDirByWc.delete(wcId)
  if (!existsSync(pending.dir)) return filePath
  // a clash with an existing name takes the "(2)" suffix rather than staying in the root
  const target = join(pending.dir, uniqueNameIn(pending.dir, basename(filePath)))
  try {
    renameSync(filePath, target)
  } catch (err) {
    console.warn('[shell] move new file into folder failed:', err)
    return filePath
  }
  afterFileMoved(filePath, target)
  return target
}

/**
 * Everything that keys on a file path follows a rename/move: recents, stars,
 * the AI chat history (project-store), the slides start-screen list and any
 * open tab (which re-grants the new path and refreshes its title).
 */
function afterFileMoved(oldPath: string, newPath: string): void {
  replaceRecentFile(oldPath, newPath)
  projectFileRenamed(oldPath, newPath)
  if (/\.pptx$/i.test(newPath)) void replaceSlidesRecentFile(oldPath, newPath)
  // git-backed version history follows the file across a rename/move; the
  // branch rename is async, so repaint the drawer again once it lands (the
  // synchronous path-change broadcast may race the ref move)
  void renameVersionBranch({
    userDataDir: app.getPath('userData'),
    oldPath,
    newPath,
  })
    .then(() => {
      if (tabManager?.isVersionsDrawerOpen()) {
        versionsDrawerRev += 1
        broadcastVersionsState()
      }
    })
    .catch(() => undefined)
  const affected = tabManager?.renameTabFile(oldPath, newPath) ?? []
  const detachedAffected = detachedRenameFile(oldPath, newPath)
  if (detachedAffected) affected.push(detachedAffected)
  for (const t of affected) {
    if (t.kind === 'slides') slidesFileRenamed(t.webContents, oldPath, newPath)
    else if (t.kind === 'docs') docsFileRenamed(t.webContents, oldPath, newPath)
    else if (t.kind === 'sheets') sheetsFileRenamed(t.webContents, oldPath, newPath)
    else if (t.kind === 'markdown') markdownFileRenamed(t.webContents, oldPath, newPath)
    else if (t.kind === 'whiteboard') whiteboardFileRenamed(t.webContents, newPath)
    else if (t.kind === 'html') htmlFileRenamed(t.webContents, oldPath, newPath)
    else if (t.kind === 'pdf') pdfFileRenamed(t.webContents, oldPath, newPath)
  }
}

function trackedFilesUnder(dir: string): string[] {
  return pathsUnder(dir, [
    ...readRecentFiles(),
    ...readStarredFiles(),
    ...projectFilePaths(),
    ...readSlidesRecentFiles(),
    ...(tabManager?.openFilePaths() ?? []),
    ...detachedFilePaths(),
  ])
}

function statMaybeFile(path: string): { isFile: () => boolean } | null {
  try {
    return statSync(path)
  } catch {
    return null
  }
}

function fileTargetSources(): FileTargetSources {
  return {
    insideAnyRoot: (p) => insideAnyRoot(p),
    trackedPaths: [
      ...readRecentFiles(),
      ...readStarredFiles(),
      ...projectFilePaths(),
      ...readSlidesRecentFiles(),
      ...(tabManager?.openFilePaths() ?? []),
      ...detachedFilePaths(),
    ],
  }
}

/** a folder moved/renamed: re-key every tracked file that lived under it */
function afterFolderMoved(oldDir: string, newDir: string, filesBefore: readonly string[]): void {
  for (const file of filesBefore) afterFileMoved(file, rebasePath(file, oldDir, newDir))
}

const folderWatchers = new Map<string, FolderWatcher>()

let fileIndexStore: FileIndexStore | null = null
let fileIndexer: FileIndexer | null = null
let searchReranker: SearchReranker | null = null

function readFileSearchSettings(): FileSearchSettings {
  return normalizeFileSearchSettings(readAppSettings(APP_SETTINGS_PATH()).fileSearch)
}

/** the search index lives in userData and follows the save folder plus recents/starred */
function ensureFileIndexer(): FileIndexer | null {
  if (fileIndexer) return fileIndexer
  try {
    fileIndexStore = new FileIndexStore(join(app.getPath('userData'), 'file-index.db'))
  } catch (e) {
    console.warn('[file-index] unavailable:', e instanceof Error ? e.message : e)
    return null
  }
  fileIndexer = new FileIndexer(fileIndexStore, extractWorkerPath, {
    roots: () => folderRootPaths().filter((root) => existsSync(root)),
    extraPaths: () => [...readRecentFiles(), ...readStarredFiles()],
    excludedFolders: excludedFolderPaths,
  })
  return fileIndexer
}

const SEARCH_EXT_FAMILY: Record<string, readonly string[]> = OPENABLE_FAMILIES

/** one recursive watcher per tree root; follows the save-folder setting and the added folders */
function ensureFolderWatchers(): void {
  const excluded = excludedFolderPaths()
  const wanted = new Set(
    folderRootPaths().filter(
      (root) =>
        existsSync(root) && (excluded.length === 0 || !isUnderExcludedFolder(root, excluded)),
    ),
  )
  for (const [root, watcher] of folderWatchers) {
    if (wanted.has(root) && watcher.active) continue
    watcher.close()
    folderWatchers.delete(root)
  }
  for (const root of wanted) {
    if (folderWatchers.has(root)) continue
    const watcher = new FolderWatcher(root, (dirs) => {
      fileIndexer?.refresh()
      for (const wc of webContents.getAllWebContents()) {
        if (!wc.isDestroyed()) wc.send(HOME_CHANNELS.folderChanged, dirs)
      }
    })
    folderWatchers.set(root, watcher)
  }
}

/**
 * Put the manual in whatever menu is currently installed.
 *
 * Every tab kind builds its own application menu, which is how File and Edit
 * stay tab-shaped — and which is also why an item added to one builder is
 * missing from the other six. F1 worked from Home and nowhere else, and the
 * manual's own shortcut table was wrong for six of the seven tab kinds.
 *
 * Injecting after the builder has run is the one place that cannot be
 * forgotten: a new tab kind gets the manual for free, and a builder that
 * already has it is left alone rather than getting a second copy.
 */
function withUserGuide(): void {
  const menu = Menu.getApplicationMenu()
  if (!menu) return
  const userGuide = {
    label: tm('menuUserGuide'),
    accelerator: 'F1',
    click: () => tabManager?.openHelpTab(),
  }
  const help = menu.items.find((item) => item.role === 'help')
  // Slides and Sheets build a File/Edit/View template with no Help menu at
  // all, so there is nothing to insert into — one is created instead. Without
  // this the manual would be reachable from four of the seven tab kinds.
  if (!help) {
    menu.append(
      Menu.buildFromTemplate([{ role: 'help', label: tm('menuHelp'), submenu: [userGuide] }])
        .items[0]!,
    )
    return
  }
  const submenu = help.submenu
  if (!submenu || submenu.items.some((i) => i.accelerator === 'F1')) return
  // A separator survives a template only *between* two real items — Electron
  // drops one at either end, so `[userGuide, separator]` builds a single item
  // and the destructure below used to hand `undefined` to `insert`, which threw
  // "Invalid item" and took the main process down on the next tab switch. The
  // third entry is filler, discarded; the type check is what stops this from
  // silently regressing if Electron's rule ever changes again.
  const [item, separator] = Menu.buildFromTemplate([
    userGuide,
    { type: 'separator' },
    { role: 'undo' },
  ]).items
  if (!item) return
  submenu.insert(0, item)
  if (separator?.type === 'separator') submenu.insert(1, separator)
}

function applyMenuFor(kind: TabKind): void {
  switch (kind) {
    case 'docs':
      buildDocsMenu()
      break
    case 'sheets':
      installSheetsMenu()
      break
    case 'slides':
      installSlidesMenu()
      break
    case 'pdf':
      buildPdfMenu()
      break
    case 'markdown':
      buildMarkdownMenu()
      break
    case 'whiteboard':
      buildHomeMenu(true)
      break
    case 'html':
      buildHtmlMenu()
      break
    default:
      buildHomeMenu()
  }
  withUserGuide()
  withViewMenu()
}

/**
 * The View › interface-scale items, shared by the home menu and every editor
 * tab. CmdOrCtrl+Alt (not Shift): Shift+= is Sheets insert-cells and Docs
 * superscript, and the View menu now exists on editor tabs too, where those
 * accelerators are taken.
 *
 * On macOS it is Cmd+Ctrl instead: Sheets binds Cmd+Opt+- / Cmd+Opt+0 to the
 * Excel-for-Mac border chords and the sheet swallows Cmd+Opt+= as well, so the
 * Option chords never reached this menu on the one tab the scale applies to.
 */
const UI_ZOOM_ACCEL =
  process.platform === 'darwin'
    ? { in: 'Cmd+Ctrl+=', out: 'Cmd+Ctrl+-', reset: 'Cmd+Ctrl+0' }
    : { in: 'CmdOrCtrl+Alt+=', out: 'CmdOrCtrl+Alt+-', reset: 'CmdOrCtrl+Alt+0' }

function uiScaleMenuItems(): MenuItemConstructorOptions[] {
  return [
    {
      label: tm('menuUiZoomIn'),
      accelerator: UI_ZOOM_ACCEL.in,
      click: () => changeUiScale(APP_SETTINGS_PATH(), 1),
    },
    {
      label: tm('menuUiZoomOut'),
      accelerator: UI_ZOOM_ACCEL.out,
      click: () => changeUiScale(APP_SETTINGS_PATH(), -1),
    },
    { type: 'separator' },
    {
      label: tm('menuUiZoomReset'),
      accelerator: UI_ZOOM_ACCEL.reset,
      click: () => changeUiScale(APP_SETTINGS_PATH(), 0),
    },
  ]
}

function viewMenuTemplate(): MenuItemConstructorOptions {
  return { label: tm('menuView'), submenu: uiScaleMenuItems() }
}

/**
 * Interface-scale items in the View menu of every tab kind. Editor menus are
 * built in the editor apps (docs/sheets/slides) or by the three shell-owned
 * builders, so rather than teaching seven menu builders about the scale, the
 * current menu is post-processed here — the same shape as withUserGuide below.
 * An existing View menu (docs, slides: document zoom) gains the items after a
 * separator; the rest get a fresh View menu inserted before the Help menu that
 * withUserGuide has just guaranteed.
 */
function withViewMenu(): void {
  const menu = Menu.getApplicationMenu()
  if (!menu) return
  const hasScale = menu.items.some((item) =>
    item.submenu?.items.some((i) => i.accelerator === UI_ZOOM_ACCEL.in),
  )
  if (hasScale) return
  const view = menu.items.find((item) => item.label === tm('menuView'))
  if (view?.submenu) {
    // build the separator together with the items: Electron drops a separator
    // that sits alone in a template
    for (const item of Menu.buildFromTemplate([{ type: 'separator' }, ...uiScaleMenuItems()])
      .items) {
      view.submenu.append(item)
    }
    // Items appended to the live application menu stay in the Electron model
    // but never reach the native macOS bar (Sheets: View showed only the system
    // "Full Screen"). Setting the menu again rebuilds the bar from the model.
    Menu.setApplicationMenu(menu)
    return
  }
  const viewItem = Menu.buildFromTemplate([viewMenuTemplate()]).items[0]!
  const helpIdx = menu.items.findIndex((item) => item.role === 'help')
  if (helpIdx === -1) menu.append(viewItem)
  else menu.insert(helpIdx, viewItem)
  // Same as above: rebuild the native bar from the updated model.
  Menu.setApplicationMenu(menu)
}

/// Interface scale (genoffice#1913). Read once at boot, then replaced by the View menu.
let currentUiScale = 1

/**
 * Stamp the stored interface scale into every renderer — now, and for any
 * window created later.
 *
 * `web-contents-created` is the hook that covers all three window kinds at
 * once: the shell window, every tab's WebContentsView, and a detached editor
 * window. Each gets it on `did-finish-load`, because a stylesheet inserted
 * before the document exists is thrown away.
 */
/** Grants die with the view: a webContents id is never reused, and a closed
 *  view's ledger entries would otherwise keep paths readable for the whole
 *  process life (the ledger comment promises this wiring; here it is). */
function installGrantRelease(): void {
  app.on('web-contents-created', (_event, contents) => {
    contents.once('destroyed', () => sharedPathGrants().release(contents.id))
  })
}

/** Next / previous tab and Ctrl+F4 (tab-keys.ts), for the shell window and
 *  every tab in it. A detached editor window has no tabs to move between;
 *  Ctrl+F4 there closes it, as ⌘W does. */
function installTabKeys(): void {
  const isMac = process.platform === 'darwin'
  app.on('web-contents-created', (_event, contents) => {
    contents.on('before-input-event', (event, input) => {
      const action = tabKeyAction(input, isMac)
      if (!action) return
      const inShell =
        contents === shellWindow?.webContents ||
        tabManager?.tabIdForWebContents(contents.id) !== undefined
      if (action === 'close') {
        // a slide show, the manual or a dialog window keeps its own Ctrl+F4
        const owner = BrowserWindow.fromWebContents(contents)
        if (!inShell && !(owner && isDetachedEditorWindow(owner))) return
        event.preventDefault()
        closeFocusedEditor()
        return
      }
      if (!inShell) return
      event.preventDefault()
      tabManager?.activateAdjacentTab(action === 'next' ? 1 : -1)
    })
  })
}

function installUiScale(): void {
  currentUiScale = readUiScale(APP_SETTINGS_PATH())
  app.on('web-contents-created', (_event, contents) => {
    contents.on('did-finish-load', () => applyUiScaleTo(contents, currentUiScale))
  })
  applyUiScaleToAll(currentUiScale)
  // A scale change moves the tab strip, so the editor views below it have to
  // move too — and the Windows/Linux caption band is sized from it.
  onUiScaleChanged((scale) => {
    currentUiScale = scale
    tabManager?.layout()
    refreshTitleBarOverlay()
  })
}

function refreshTitleBarOverlay(): void {
  if (process.platform === 'darwin' || !shellWindow || shellWindow.isDestroyed()) return
  shellWindow.setTitleBarOverlay(tabStripOverlay(nativeTheme.shouldUseDarkColors, currentUiScale))
}

function createShellWindow(): void {
  // Last session's geometry, when a display can still show it (issue #2049).
  // A saved position on an unplugged monitor falls back to the default
  // placement rather than opening where it cannot be grabbed.
  const restored = readShellWindowState(
    APP_SETTINGS_PATH(),
    screen.getAllDisplays().map((display) => display.workArea),
  )
  const win = new BrowserWindow({
    width: restored?.width ?? SHELL_WINDOW_DEFAULT_WIDTH,
    height: restored?.height ?? SHELL_WINDOW_DEFAULT_HEIGHT,
    // x/y only when a saved position survived validation; omitting them keeps
    // Electron's default placement on a first run
    ...(restored ? { x: restored.x, y: restored.y } : {}),
    minWidth: SHELL_WINDOW_MIN_WIDTH,
    minHeight: SHELL_WINDOW_MIN_HEIGHT,
    title: 'GenOffice',
    // Paint the theme's surface before the renderer's first frame so the window
    // does not flash white in dark mode. nativeTheme.themeSource is already set
    // from the saved theme in app.whenReady, before this window is created.
    // macOS uses vibrancy below, which must stay transparent.
    ...(process.platform === 'darwin'
      ? {}
      : { backgroundColor: shellWindowBackground(nativeTheme.shouldUseDarkColors) }),
    // vibrancy: editor modules punch translucent regions (e.g. the slides
    // thumbnail pane) through to the desktop
    ...(process.platform === 'darwin'
      ? { titleBarStyle: 'hiddenInset' as const, vibrancy: 'sidebar' as const }
      : {
          // the tab strip is the title bar, as on macOS; the application menu
          // stays registered for its accelerators and opens from the strip's
          // menu button (Alt still reveals the native bar where one exists)
          titleBarStyle: 'hidden' as const,
          titleBarOverlay: tabStripOverlay(nativeTheme.shouldUseDarkColors, currentUiScale),
          autoHideMenuBar: true,
        }),
    webPreferences: {
      preload: join(__dirname, '../preload/index.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  // the stored rectangle is the normal-state one, so a maximized session
  // reopens maximized instead of as a screen-sized ordinary window
  if (restored?.maximized) win.maximize()
  shellWindow = win
  nativeTheme.on('updated', refreshTitleBarOverlay)
  win.once('closed', () => nativeTheme.off('updated', refreshTitleBarOverlay))
  // dragging the window by the tab strip's blank (draggable) area produces no
  // DOM event anywhere — will-move is the only signal to dismiss popovers
  win.on('will-move', () => broadcastChromePressed())
  // remember the window's position and size for the next launch (issue #2049)
  installShellWindowBoundsPersistence(APP_SETTINGS_PATH(), win)
  // A detached editor window claims the process-global menu/active-editor targets
  // while focused; take them back when the shell window regains focus. Keyboard
  // focus must land back on the active tab's view too — regaining window focus
  // gives it to the chrome webContents, leaving typing dead in the document.
  win.on('focus', () => {
    tabManager?.refreshActiveTargets()
    tabManager?.focusActiveView()
  })

  const manager = new TabManager(
    win,
    () => {
      win.webContents.send(TABS_CHANNELS.changed, manager.list())
      publishOpenDocumentsIfOwner([...manager.openFilePaths(), ...detachedFilePaths()])
      // The drawer versions the ACTIVE tab: a tab switch drops any menu-time
      // path pin and repaints the drawer for the new active document
      versionsDrawerOverridePath = null
      if (manager.isVersionsDrawerOpen()) broadcastVersionsState()
    },
    applyMenuFor,
    // no extension: these tabs have no file on disk yet; the title becomes the
    // real filename (the localized untitled default + .docx etc.) once the first save lands
    (kind) =>
      kind === 'whiteboard'
        ? tm('untitledWhiteboard')
        : kind === 'help'
          ? tm('menuUserGuide')
          : kind === 'docs'
            ? tm('untitledDoc')
            : kind === 'slides'
              ? tm('untitledDeck')
              : kind === 'markdown'
                ? tm('untitledMarkdown')
                : kind === 'html'
                  ? tm('untitledHtml')
                  : tm('untitledSheet'),
    // the tab strip is interface chrome, so its height follows the scale
    () => currentUiScale,
  )
  tabManager = manager
  // the versions drawer repaints the chrome whenever its open state flips
  // (setVersionsDrawer re-fits the editor view's bounds on the same call)
  manager.onVersionsDrawerChanged = () => broadcastVersionsState()
  // Save As / first save / rename: the drawer follows the tab to its new path
  // (a pinned override that pointed at the old path follows too)
  manager.onFilePathChanged = (oldPath, newPath) => {
    if (oldPath && versionsDrawerOverridePath === oldPath) {
      versionsDrawerOverridePath = newPath
    }
    if (manager.isVersionsDrawerOpen()) {
      versionsDrawerRev += 1
      broadcastVersionsState()
    }
  }
  // A Docs renderer reports its first painted frame; reveal the new tab only
  // then so an OS file drop never flashes a blank white WebContentsView (#3457).
  ipcMain.on('app:tab-ready', (event) => manager.revealReadyTab(event.sender.id))
  const hoverCard = createTabHoverCard(win, () => tabStripHeight(currentUiScale))
  tabHoverCard = hoverCard
  win.once('closed', () => {
    if (tabHoverCard === hoverCard) tabHoverCard = null
  })
  manager.setClosedListener((closed) => recentlyClosed.push(closed))
  const stopSleepSweeper = manager.startSleepSweeper(tabSleepEnabled)
  win.once('closed', stopSleepSweeper)

  // Docking: a detached window dragged over this window's tab strip hands its
  // document back. The strip reports the insertion slot for each preview
  // (lastDockIndex); the slot is consumed by the dock that follows.
  setDockHost({
    band: () => dockBandFor(win, currentUiScale),
    preview: (x) => {
      if (!win.isDestroyed())
        win.webContents.send(TABS_CHANNELS.dockPreview, x === null ? null : { x })
    },
    dock: (tab) => {
      const index = lastDockIndex
      lastDockIndex = undefined
      if (!win.isDestroyed()) win.webContents.send(TABS_CHANNELS.dockPreview, null)
      manager.attachTab(tab, index)
      if (win.isMinimized()) win.restore()
      win.show()
      win.focus()
    },
  })

  // pushRecent-triggered docs menu rebuilds must not clobber the active tab's
  // menu; a focused detached docs window owns the menu just like an active tab
  setDocsMenuGate(
    () =>
      focusedDetachedKind() === 'docs' || manager.list().some((t) => t.active && t.kind === 'docs'),
  )

  setDocsShellWindow(win)
  setSheetsShellWindow(win)
  setDocsHostWindowHook((wc) => detachedWindowForWebContents(wc.id))
  setSheetsHostWindowHook((wc) => detachedWindowForWebContents(wc.id))
  // the cross-workbook range picker returns focus to the editing tab
  setSheetsActivateTabHook((wcId) => {
    const tabId = tabManager?.tabIdForWebContents(wcId)
    if (tabId !== undefined) tabManager?.activateTab(tabId)
  })
  setSlidesShellWindow(win)
  setSlidesHostWindowHook((wc) => detachedWindowForWebContents(wc.id))
  setSlidesShowBleed((wc, on) => manager.setContentBleed(wc, on))
  setHtmlPresentHooks({
    setBleed: (wc, on) => manager.setContentBleed(wc, on),
    hostWindow: (wc) => detachedWindowForWebContents(wc.id) ?? win,
    openTab: (owner, title) => {
      manager.openHtmlPresentTab(owner, title)
      return true
    },
    closeTab: (wc) => {
      const id = manager.tabIdForWebContents(wc.id)
      if (id) void manager.closeTab(id)
      return !!id
    },
  })
  // A detached docs/sheets window can outlive the shell window; its hooks must
  // then reach the live tab manager (recreating the shell), never this closure's.
  setDocsShellHooks({
    openTab: (openPath, options) => ensureTabManager().openDocsTab(openPath, options),
    openAiDocTab: (content) =>
      ensureTabManager().openDocsTab(undefined, { newBlank: true, aiContent: content }),
    openResultDocTab: (doc) => ensureTabManager().openDocsTab(undefined, { resultDoc: doc }),
    // the strip's documents, then the windows dragged out of it; a focused
    // window of its own is where switching starts, not the strip's active tab
    listTabs: () => {
      const windows = detachedTabsOf('docs')
      const away = windows.some((w) => w.focused)
      return [
        ...(tabManager?.list() ?? [])
          .filter((t) => t.kind === 'docs')
          .map((t) => ({ id: t.id, title: t.title, focused: t.active && !away })),
        ...windows,
      ]
    },
    focusTab: (id) => {
      if (activateDetached(id)) return
      tabManager?.activateTab(id)
      if (shellWindow && !shellWindow.isDestroyed()) {
        if (shellWindow.isMinimized()) shellWindow.restore()
        shellWindow.focus()
      }
    },
    arrangeAll: arrangeDocsWindows,
    gatherWindows: gatherDocsWindows,
    detachedWindowCount: () => detachedWindowsOf('docs').length,
    docsWindows: () => [
      ...(shellWindow && tabManager?.list().some((t) => t.active && t.kind === 'docs')
        ? [shellWindow]
        : []),
      ...detachedWindowsOf('docs'),
    ],
    // ⌘W in a detached docs window closes that window (its own close guard runs)
    closeActiveTab: () => {
      const focused = BrowserWindow.getFocusedWindow()
      if (focused && focused !== win) focused.close()
      else tabManager?.closeActiveTab()
    },
    openGeneratedPath: (path) => openGeneratedDocument(path),
    fileMoved: afterFileMoved,
  })
  setSheetsCloseTabHook(() => {
    const focused = BrowserWindow.getFocusedWindow()
    if (focused && focused !== win) focused.close()
    else tabManager?.closeActiveTab()
  })
  // ⌘W targets the focused window: in a detached slides editor window it closes
  // that window (running its own close guard), not the shell's active tab
  setSlidesCloseTabHook(() => {
    const focused = BrowserWindow.getFocusedWindow()
    if (focused && focused !== win) focused.close()
    else manager.closeActiveTab()
  })
  setSlidesNewDeckHook(() => newSlideTab())
  // When ⌘O opens a file inside a tab, sync the tab title/path (used for de-dup by path) and record it as recent.
  // The first save / save-as fires this too, so applyPendingDir also runs here.
  setSheetsWorkbookOpenedHook((wc, path) => {
    if (isHiddenExportPath(path)) return
    manager.setTabFileFor(wc.id, path)
    detachedSetFileFor(wc.id, path)
    recordRecentFile(path)
  })
  setSlidesOpenedHook((wc, path) => {
    if (isHiddenExportPath(path)) return
    manager.setTabFileFor(wc.id, path)
    detachedSetFileFor(wc.id, path)
    recordRecentFile(path)
    applyPendingDir(wc.id, path)
  })
  setSlidesFileMovedHook(afterFileMoved)
  // docs' save-as / silent first save lands on a new path → sync the tab title too
  setDocsFileSavedHook((wc, path) => {
    manager.setTabFileFor(wc.id, path)
    detachedSetFileFor(wc.id, path)
    recordRecentFile(path)
    return applyPendingDir(wc.id, path)
  })
  // ⌘O / open-path inside a docs tab: sync the tab title immediately, same
  // contract as the sheets/slides opened hooks (a plain save to the original
  // path never renames the tab, so the open must — r115)
  setDocsFileOpenedHook((wcId, path) => {
    if (isHiddenExportPath(path)) return
    manager.setTabFileFor(wcId, path)
    detachedSetFileFor(wcId, path)
    recordRecentFile(path)
    applyPendingDir(wcId, path)
  })
  // markdown untitled first save / Save As lands on a new path
  setMarkdownFileSavedHook((wc, path) => {
    manager.setTabFileFor(wc.id, path)
    detachedSetFileFor(wc.id, path)
    recordRecentFile(path)
    applyPendingDir(wc.id, path)
  })
  setHtmlFileSavedHook((wc, path) => {
    manager.setTabFileFor(wc.id, path)
    detachedSetFileFor(wc.id, path)
    recordRecentFile(path)
    applyPendingDir(wc.id, path)
  })
  setHtmlProvisionalTitleHook((wc, title) => {
    manager.setTabTitleFor(wc.id, title)
    detachedSetTitleFor(wc.id, title)
  })
  // A redacted copy becomes this tab's document; the source still exists.
  setPdfRedactionSavedHook((wc, path) => {
    manager.setTabFileFor(wc.id, path)
    detachedSetFileFor(wc.id, path)
    recordRecentFile(path)
    applyPendingDir(wc.id, path)
  })
  // pdf content-derived auto-rename: the file moved on disk, follow it everywhere
  setPdfRenamedHook((wc, oldPath, newPath) => {
    manager.setTabFileFor(wc.id, newPath)
    detachedSetFileFor(wc.id, newPath)
    replaceRecentFile(oldPath, newPath)
    projectFileRenamed(oldPath, newPath)
  })
  // markdown "convert & open in Docs" → route the fresh .docx to a docs tab
  setMarkdownDocxExportedHook((path) => {
    openDocumentPath(path)
  })
  // Word export to a path already open in a docs tab: close that tab before the file is
  // written (its unsaved-changes prompt applies, and a later save of the stale document
  // could otherwise overwrite the export); a cancelled close aborts the export.
  setHtmlDocxExportPrepareHook(async (path) => {
    const stale = manager.findDocsTabByPath(path)
    if (!stale) return true
    const active = manager.list().find((t) => t.active)?.id
    await manager.closeTab(stale)
    if (active && active !== stale) manager.activateTab(active)
    return !manager.findDocsTabByPath(path)
  })
  setHtmlDocxExportedHook((path) => {
    openDocumentPath(path)
  })

  // Closing the whole window walks every dirty sheets/pdf/slides/docs tab through
  // the same save/don't-save/cancel prompt; any cancel aborts the close. An
  // all-clean close is left untouched, so ⌘Q keeps quitting the app.
  installShellCloseGuard(win, manager)

  win.on('closed', () => {
    if (shellWindow === win) shellWindow = null
    if (tabManager === manager) {
      // a clean close releases a still-armed restore: it must not count as a
      // crashed attempt at the next launch
      pendingRestoreRelease?.flush()
      // the close guard has already settled every unsaved tab, so the tabs left are the session
      if (restoreLastSessionEnabled(readAppSettings(APP_SETTINGS_PATH()))) {
        // A new spreadsheet is in the import root until its first save. That file goes
        // with the tab, and the next launch offers the recovery copy instead.
        const importRoot = join(app.getPath('temp'), 'genoffice-imports')
        const leftOut = [...excludedFolderPaths(), importRoot]
        try {
          writeAppSettings(APP_SETTINGS_PATH(), {
            [LAST_SESSION_DOCUMENTS_KEY]: [...new Set(manager.openFilePaths())].filter(
              (p) => !isUnderExcludedFolder(p, leftOut),
            ),
          })
        } catch (err) {
          console.warn('[shell] could not save the session documents:', err)
        }
      }
      tabManager = null
      setDockHost(null)
      publishAllOpenDocuments()
    }
  })

  if (process.env.ELECTRON_RENDERER_URL) {
    void win.loadURL(process.env.ELECTRON_RENDERER_URL)
  } else {
    void win.loadFile(join(__dirname, '../renderer/index.html'))
  }
}

// ---- routing: one dispatch function for every open path ----

/**
 * Single source of truth for the open-dialog filter. .doc/.dot and .ppt route
 * into the docs/slides import filters (converted copies).
 */
const OPEN_DIALOG_EXTENSIONS = [...OPENABLE_EXTENSIONS]

function notifyUnsupportedFile(filePath: string): void {
  const ext = extname(filePath).slice(1).toLowerCase() || basename(filePath)
  showAppWarning(tm('errUnsupportedExt', { ext }))
}

/** shell-hosted warning box; focused when a shell window exists, standalone otherwise */
function showAppWarning(message: string): void {
  const options = { type: 'warning' as const, message }
  if (shellWindow) {
    shellWindow.show()
    shellWindow.focus()
    void dialog.showMessageBox(shellWindow, options)
  } else {
    void dialog.showMessageBox(options)
  }
}

/**
 * Files dropped from the OS into any renderer arrive via installDropOpenBridge
 * and route through the normal File > Open pipeline; detached editor windows
 * can host the drop target, so the shell must reveal itself after opening.
 */
const droppedFilesDeps = (placement?: DocsDropPlacement) => ({
  openDocumentPath: (path: string) => openDocumentPath(path, placement, false, true),
  revealShellWindow,
  showWarning: showAppWarning,
  unsupportedMessage: (exts: string[]) =>
    unsupportedDropMessage(exts, legacyVisioMessage, (rest) =>
      tm('errUnsupportedExt', { ext: rest.join(', ') }),
    ),
})

function registerDroppedFilesIpc(): void {
  ipcMain.on(DROP_OPEN_CHANNEL, (event, raw: unknown, afterTabId: unknown) => {
    // the drop itself is the user action: grant the paths for this view so
    // editor reads of what was just dropped verify against the ledger
    sharedPathGrants().grant(event.sender.id, seenFilePaths(raw))
    const placement =
      event.sender === shellWindow?.webContents && typeof afterTabId === 'string'
        ? { afterTabId }
        : undefined
    handleDroppedFiles(raw, droppedFilesDeps(placement))
  })
  // the grant-ledger feed for page-handled drops (AI attachment panels,
  // image inserts) and clipboard file pastes: the preload bridge records
  // every OS file drop/paste it resolves, claimed or not
  ipcMain.on(USER_FILE_PATHS_SEEN_CHANNEL, (event, raw: unknown) => {
    sharedPathGrants().grant(event.sender.id, seenFilePaths(raw))
  })
}

/** the single router: extension decides which module owns the file; false = nothing opened */
function openDocumentPath(
  filePath: string,
  placement?: DocsDropPlacement,
  background = false,
  deferReveal = false,
): boolean {
  const opened = routeDocumentPath(filePath, placement, background, deferReveal)
  if (opened) {
    recordStarPromptDocOpen()
    // extension only — never the file name or path
    analytics.track('file_open', { ext: extname(filePath).slice(1).toLowerCase() })
  }
  return opened
}

/**
 * Open a just-written export. Unlike File > Open, an already-open PDF tab is
 * reloaded from disk so a re-export to the same path shows the new bytes
 * instead of the previous in-memory document (which may also hold unsaved
 * annotations). In-memory edits on that tab are discarded — Save would
 * overwrite the file we just exported.
 */
function openGeneratedDocument(filePath: string): boolean {
  if (isHiddenExportPath(filePath)) return true
  if (tabManager && PDF_RE.test(filePath)) {
    const existing = tabManager.findPdfTabByPath(filePath)
    if (existing) {
      tabManager.reloadTab(existing)
      tabManager.activateTab(existing)
      return true
    }
  }
  return openDocumentPath(filePath)
}

/** Tracks the last insertion anchor for one drop of one or more Docs files. */
interface DocsDropPlacement {
  afterTabId: string
}

function routeDocumentPath(
  filePath: string,
  placement?: DocsDropPlacement,
  /** add the tab without showing it; an already open one stays where it is (genoffice#2990) */
  background = false,
  /** defer revealing a new Docs view until its renderer paints (OS drops, #3457) */
  deferReveal = false,
): boolean {
  if (!existsSync(filePath)) return false
  // a detached editor window already shows this file — focus it, never a second
  // copy; a background open leaves that window where it is
  if (background ? findDetachedTabByPath(filePath) !== undefined : focusDetachedByPath(filePath))
    return true
  if (!tabManager) return false
  if (DOCX_RE.test(filePath)) {
    recordRecentFile(filePath)
    const existing = tabManager.findDocsTabByPath(filePath)
    if (existing) {
      if (!background) tabManager.activateTab(existing)
    } else if (background) tabManager.addBackgroundTab('docs', filePath)
    else {
      const newTabId = tabManager.openDocsTab(filePath, {
        ...placement,
        deferReveal,
      })
      // Advance only for new tabs so existing files keep their positions.
      if (placement) placement.afterTabId = newTabId
    }
    return true
  }
  if (XLSX_RE.test(filePath)) {
    recordRecentFile(filePath)
    const existing = tabManager.findSheetsTabByPath(filePath)
    if (existing) {
      if (!background) tabManager.activateTab(existing)
    } else if (background) {
      tabManager.addBackgroundTab('sheets', filePath)
    } else {
      tabManager.openSheetsTab(filePath)
      startQueuedWorkbookNudge()
    }
    return true
  }
  if (PPTX_RE.test(filePath)) {
    recordRecentFile(filePath)
    const existing = tabManager.findSlidesTabByPath(filePath)
    if (existing) {
      if (!background) tabManager.activateTab(existing)
    } else if (background) {
      tabManager.addBackgroundTab('slides', filePath)
    } else {
      // For a new tab the path goes through the pending queue; the renderer consumes it after mounting
      tabManager.openSlidesTab(filePath)
    }
    return true
  }
  if (PDF_RE.test(filePath)) {
    recordRecentFile(filePath)
    const existing = tabManager.findPdfTabByPath(filePath)
    if (existing) {
      if (!background) tabManager.activateTab(existing)
    } else if (background) tabManager.addBackgroundTab('pdf', filePath)
    else tabManager.openPdfTab(filePath)
    return true
  }
  if (TEXT_RE.test(filePath)) {
    recordRecentFile(filePath)
    const existing = tabManager.findMarkdownTabByPath(filePath)
    if (existing) {
      if (!background) tabManager.activateTab(existing)
    } else if (background) tabManager.addBackgroundTab('markdown', filePath)
    else tabManager.openMarkdownTab(filePath)
    return true
  }
  if (HTML_RE.test(filePath)) {
    recordRecentFile(filePath)
    const existing = tabManager.findHtmlTabByPath(filePath)
    if (existing) {
      if (!background) tabManager.activateTab(existing)
    } else if (background) tabManager.addBackgroundTab('html', filePath)
    else tabManager.openHtmlTab(filePath)
    return true
  }
  if (WHITEBOARD_RE.test(filePath)) {
    recordRecentFile(filePath)
    const existing = tabManager.findWhiteboardTabByPath(filePath)
    if (existing) {
      if (!background) tabManager.activateTab(existing)
    } else if (background) tabManager.addBackgroundTab('whiteboard', filePath)
    else tabManager.openWhiteboardTab(filePath)
    return true
  }
  if (LEGACY_VISIO_RE.test(filePath)) {
    showAppWarning(legacyVisioMessage())
    return false
  }
  notifyUnsupportedFile(filePath)
  return false
}

/**
 * "New spreadsheet" no longer drops a file in the default folder up front: the
 * blank workbook is created in a temp directory and its first Save goes through
 * Save As (the same path an .xls/.tsv import takes), so a new tab that is
 * closed without saving leaves nothing behind to delete by hand — the temp
 * directory is discarded with the session. The save pipeline still needs a real
 * file to edit, hence the backing workbook rather than the in-memory blank grid.
 * Falls back to a file in the default folder, then to the in-memory blank tab.
 */
async function newSheetTab(recoverAs?: string): Promise<void> {
  // recoverAs: the would-be path of a new workbook whose recovery copy
  // survived a crash; the sheets module offers it under that name
  const dir = newFileDir('sheet')
  let suggestedPath = recoverAs ?? uniquePathIn(dir, `${tm('untitledSheet')}.xlsx`)
  // nothing is on disk yet, so two new tabs would otherwise be promised the same name
  for (let i = 2; !recoverAs && sheetsSuggestedPathTaken(suggestedPath); i++)
    suggestedPath = uniquePathIn(dir, `${tm('untitledSheet')} ${i}.xlsx`)
  try {
    // under the import root so the session-close cleanup removes it like an import copy
    const tempDir = join(app.getPath('temp'), 'genoffice-imports', randomUUID())
    mkdirSync(tempDir, { recursive: true })
    const backingPath = join(tempDir, basename(suggestedPath))
    // reserve the name before the first await so a second new tab picks another;
    // the first Save As starts from the name the file would have had
    markSheetsUnsavedNew(backingPath, suggestedPath, tempDir)
    try {
      await atomicWriteFile(backingPath, await blankXlsxBuffer())
    } catch (err) {
      unmarkSheetsUnsavedNew(backingPath)
      throw err
    }
    // eligible for content-derived auto-rename after the first AI generation
    markSheetsUntitledPath(backingPath)
    tabManager?.openSheetsTab(backingPath)
    startQueuedWorkbookNudge()
    // no recent-file entry yet: there is no user-visible file until it is saved
    recordStarPromptDocOpen()
    analytics.track('file_new', { kind: 'xlsx' })
  } catch (err) {
    console.warn('[shell] temp workbook create failed, writing to the default folder:', err)
    try {
      await atomicWriteFile(suggestedPath, await blankXlsxBuffer())
      markSheetsUntitledPath(suggestedPath)
      // route directly (not via openDocumentPath) so creating a sheet emits
      // only file_new — the file_open event is reserved for opening existing files
      if (routeDocumentPath(suggestedPath)) recordStarPromptDocOpen()
      analytics.track('file_new', { kind: 'xlsx' })
    } catch (fallbackErr) {
      console.warn(
        '[shell] blank workbook create failed, opening in-memory blank tab:',
        fallbackErr,
      )
      try {
        tabManager?.openSheetsTab(undefined, { newBlank: true })
      } catch (finalErr) {
        surfaceNewTabError(finalErr)
      }
    }
  }
}

/**
 * A throw anywhere in the create-tab path (view creation, sidecar resolution,
 * renderer load) used to be swallowed by `void`-ed promises and ipc-invoke
 * rejections, so the click looked like a pure no-op — the exact "AI Sheets /
 * AI Slides do nothing" alpha report. Surface the failure instead.
 */
function surfaceNewTabError(err: unknown): void {
  console.error('[shell] new tab failed:', err)
  showErrorDialog(shellWindow, tm('errNewTabFailed'), err)
}

function newDocTab(): void {
  try {
    bindPendingDir('doc', tabManager?.openDocsTab(undefined, { newBlank: true }))
    // creating a document is as much a value moment as opening one
    recordStarPromptDocOpen()
    analytics.track('file_new', { kind: 'docx' })
  } catch (err) {
    surfaceNewTabError(err)
  }
}

/** MCP: open a blank docs tab and return its webContents id, for the visible-editor bridge */
function openBlankDocsTabForMcp(): number {
  if (!tabManager) throw new Error('GenOffice is not ready')
  const tabId = tabManager.openDocsTab(undefined, { newBlank: true })
  const view = tabManager.docsTabs().find((t) => t.id === tabId)
  if (!view) throw new Error('the new document tab could not be opened')
  recordStarPromptDocOpen()
  analytics.track('file_new', { kind: 'docx' })
  return view.webContents.id
}

/**
 * MCP: open a blank sheets tab and return its webContents id, for the
 * visible-grid bridge. Like the app's own "new spreadsheet", a real blank
 * .xlsx is created up front (the save pipeline needs an on-disk workbook;
 * the fallback in-memory demo grid cannot save) — but the AI auto-rename
 * marking is skipped, the file name is the agent's business.
 */
async function openBlankSheetsTabForMcp(): Promise<number> {
  if (!tabManager) throw new Error('GenOffice is not ready')
  const filePath = uniquePathIn(defaultSaveDir(), `${tm('untitledSheet')}.xlsx`)
  await atomicWriteFile(filePath, await blankXlsxBuffer())
  const tabId = tabManager.openSheetsTab(filePath)
  const view = tabManager.sheetsTabs().find((t) => t.id === tabId)
  if (!view) {
    // the tab never appeared, so nothing will ever consume this file
    try {
      rmSync(filePath)
    } catch (error) {
      console.warn('[mcp] could not remove the unused blank workbook:', error)
    }
    throw new Error('the new spreadsheet tab could not be opened')
  }
  const wcId = view.webContents.id
  mcpBlankSheetPaths.set(wcId, filePath)
  view.webContents.once('destroyed', () => mcpBlankSheetPaths.delete(wcId))
  // Same nudge the interactive path uses: the renderer subscribes to the open
  // action only after Univer mounts, so a single push can land in the void on a
  // cold start and leave the tab sitting on a blank in-memory workbook.
  startQueuedWorkbookNudge()
  recordStarPromptDocOpen()
  analytics.track('file_new', { kind: 'xlsx' })
  return view.webContents.id
}

/** backing files of blank sheets tabs created by the MCP session tools */
const mcpBlankSheetPaths = new Map<number, string>()

/**
 * MCP: drop a blank sheets tab whose session never became ready, and delete the
 * empty workbook created for it. Without this a failed `create_session` leaves
 * an orphan tab plus an .xlsx in the default save folder that the user never
 * asked for — and nothing in the MCP surface can clean either one up.
 */
function abandonBlankSheetsTabForMcp(wcId: number): void {
  const manager = tabManager
  const filePath = mcpBlankSheetPaths.get(wcId)
  mcpBlankSheetPaths.delete(wcId)
  if (!manager) return
  // the grid may already be usable while the MCP bridge is not: keep anything the user typed
  if (manager.dirtySheetsTabs().some((t) => t.webContents.id === wcId)) return
  if (!abandonBlankTabForMcp(manager.sheetsTabs(), wcId)) return
  if (!filePath) return
  try {
    if (existsSync(filePath)) rmSync(filePath)
  } catch (error) {
    console.warn('[mcp] could not remove the unused blank workbook:', error)
  }
}

/**
 * MCP: close a tab whose session never became ready. Returns false when the
 * tab could not be closed (it is already gone, or the close failed).
 */
function abandonBlankTabForMcp(
  tabs: Array<{ id: string; webContents: WebContents }>,
  wcId: number,
): boolean {
  const tab = tabs.find((t) => t.webContents.id === wcId)
  if (!tab || !tabManager) return false
  try {
    return tabManager.closeTabWithoutPrompt(tab.id)
  } catch (error) {
    console.warn('[mcp] could not close the unused tab:', error)
    return false
  }
}

/** MCP: open a blank slides tab and return its webContents id, for the visible-deck bridge */
function openBlankSlidesTabForMcp(): number {
  if (!tabManager) throw new Error('GenOffice is not ready')
  const tabId = tabManager.openSlidesTab()
  const view = tabManager.slidesTabs().find((t) => t.id === tabId)
  if (!view) throw new Error('the new presentation tab could not be opened')
  recordStarPromptDocOpen()
  analytics.track('file_new', { kind: 'pptx' })
  return view.webContents.id
}

function newSlideTab(): void {
  try {
    bindPendingDir('slide', tabManager?.openSlidesTab())
    recordStarPromptDocOpen()
    analytics.track('file_new', { kind: 'pptx' })
  } catch (err) {
    surfaceNewTabError(err)
  }
}

function newMarkdownTab(): void {
  try {
    bindPendingDir('markdown', tabManager?.openMarkdownTab())
    recordStarPromptDocOpen()
    analytics.track('file_new', { kind: 'md' })
  } catch (err) {
    surfaceNewTabError(err)
  }
}

function newWhiteboardTab(opts?: NewFileOpts): void {
  try {
    rememberPendingDir('whiteboard', opts)
    tabManager?.openWhiteboardTab(undefined, newFileDir('whiteboard'))
  } catch (err) {
    surfaceNewTabError(err)
  }
}

function newHtmlTab(): void {
  try {
    bindPendingDir('html', tabManager?.openHtmlTab())
    recordStarPromptDocOpen()
    analytics.track('file_new', { kind: 'html' })
  } catch (err) {
    surfaceNewTabError(err)
  }
}

/**
 * "New PDF" creates a blank single-page .pdf in the default folder up front and
 * opens it as a regular file tab — the PDF module has no in-memory blank mode
 * (openPdfTab requires a path), same pattern as the blank workbook above.
 */
async function newPdfTab(): Promise<void> {
  try {
    const filePath = uniquePathIn(newFileDir('pdf'), `${tm('untitledPdf')}.pdf`)
    await atomicWriteFile(filePath, await blankPdfBuffer())
    // Opt the file into content-derived auto-naming on its first save
    markPdfUntitledPath(filePath)
    // route directly (not via openDocumentPath) so creating a pdf emits only
    // file_new and counts one doc-open — same as the blank workbook above
    if (routeDocumentPath(filePath)) recordStarPromptDocOpen()
    analytics.track('file_new', { kind: 'pdf' })
  } catch (err) {
    surfaceNewTabError(err)
  }
}

/**
 * The sheets renderer subscribes to menu actions only after Univer finishes
 * mounting (seconds on cold start), so a single 'open' can fire into the
 * void. Re-send until the queued workbook is consumed; consumption clears the
 * queue entry main-side (sheets-main), which stops the loop. The nudge only
 * reaches the active tab, so it gates on that tab's own queue entry —
 * background tabs from a multi-select Open pull their path themselves via the
 * renderer's has-queued-workbook poll.
 */
let workbookNudgeTimer: ReturnType<typeof setInterval> | null = null

function startQueuedWorkbookNudge(): void {
  if (workbookNudgeTimer) clearInterval(workbookNudgeTimer)
  const startedAt = Date.now()
  sendSheetsMenuAction('open')
  workbookNudgeTimer = setInterval(() => {
    if (
      !hasActiveQueuedWorkbook() ||
      Date.now() - startedAt > 30_000 ||
      !tabManager?.findSheetsTab()
    ) {
      if (workbookNudgeTimer) clearInterval(workbookNudgeTimer)
      workbookNudgeTimer = null
      return
    }
    sendSheetsMenuAction('open')
  }, 700)
}

// ---- home IPC ----

function statEntries(paths: string[]): Promise<RecentEntry[]> {
  return statPathEntriesAsync(paths, new Set(readStarredFiles()))
}

function registerHomeIpc(): void {
  // signed-in means GenOffice's own device-code login; the shared gsk CLI key
  // is only a silent fallback, deliberately not shown here to nudge users onto our key
  ipcMain.handle(HOME_CHANNELS.accountStatus, async () => {
    if (!loadGenofficeAuth()) return { loggedIn: false }
    await proxyBootstrap
    const info = await gskLoginInfo()
    if (info) return { loggedIn: true, email: info.email, creditBalance: info.creditBalance }
    // login-info answering 401 drops an expired key: report signed-out right away
    return { loggedIn: !!loadGenofficeAuth() }
  })

  // login progress is streamed to the requesting renderer; the auth URL is
  // kept main-side so the "open manually" rescue never opens a renderer-supplied URL
  let pendingLoginUrl = ''
  ipcMain.handle(HOME_CHANNELS.accountLogin, async (event) => {
    analytics.track('login_click')
    const sender = event.sender
    pendingLoginUrl = ''
    await proxyBootstrap
    const send = (payload: AccountLoginEvent) => {
      if (!sender.isDestroyed()) sender.send(HOME_CHANNELS.accountLoginEvent, payload)
    }
    // open the browser on the first url event only; later events refresh the rescue URL
    let opened = false
    const launched = startGenofficeLogin((progress) => {
      if (progress.url) {
        pendingLoginUrl = progress.url
        if (!opened) {
          opened = true
          void shell.openExternal(progress.url)
        }
      }
      if (progress.phase === 'success') analytics.track('login_success')
      send(progress)
    })
    if (launched) send({ phase: 'launched' })
    return launched
  })

  ipcMain.handle(HOME_CHANNELS.accountLoginOpenUrl, () => {
    if (pendingLoginUrl) void shell.openExternal(pendingLoginUrl)
  })

  ipcMain.handle(HOME_CHANNELS.accountLogout, async () => {
    await genofficeLogout()
    // the cloud projects cache belongs to the account that just signed out
    clearCloudProjectsStore(cloudProjectsStorePath())
  })

  ipcMain.handle(HOME_CHANNELS.getAppVersion, (): string => app.getVersion())

  ipcMain.handle(HOME_CHANNELS.recents, (_event, query: unknown): Promise<RecentPage> =>
    pageRecentPaths(readRecentFiles(), query, new Set(readStarredFiles())),
  )

  ipcMain.handle(HOME_CHANNELS.searchFiles, (_event, raw: unknown): FileSearchPage => {
    const query = (raw && typeof raw === 'object' ? raw : {}) as Partial<FileSearchQuery>
    const indexer = ensureFileIndexer()
    if (!indexer || !fileIndexStore) {
      return { hits: [], total: 0, index: { indexed: 0, pending: 0, scanning: false } }
    }
    // an open search box is the moment a stale index shows; rescan at most once a minute
    indexer.refreshIfStale(60_000)
    const q = typeof query.q === 'string' ? query.q.trim().slice(0, 200) : ''
    const filter = typeof query.ext === 'string' ? query.ext : ''
    const exts = filter && filter !== 'all' ? (SEARCH_EXT_FAMILY[filter] ?? [filter]) : undefined
    const offset = Number.isFinite(query.offset) ? Math.max(0, Math.floor(query.offset!)) : 0
    const limit = Number.isFinite(query.limit) ? Math.max(0, Math.floor(query.limit!)) : 50
    const starred = new Set(readStarredFiles())
    const result = q ? fileIndexStore.search(q, { exts, offset, limit }) : { hits: [], total: 0 }
    return {
      hits: result.hits.map((h) => ({ ...h, starred: starred.has(h.path) })),
      total: result.total,
      index: indexer.progress(),
    }
  })

  // Knowledge-base channel: the AI-side read access to the reader's starred
  // files (docs wires these into its panel; see knowledge-base.ts). Path
  // arguments are validated against the starred set — a corpus file is the
  // only thing a knowledge tool may read.
  ipcMain.handle('kb:list', (): unknown => listKnowledgeFiles(readStarredFiles()))

  ipcMain.handle('kb:search', (_event, raw: unknown): unknown => {
    const query = (raw && typeof raw === 'object' ? raw : {}) as { q?: unknown; limit?: unknown }
    const q = typeof query.q === 'string' ? query.q : ''
    const limitRaw = Number(query.limit)
    const limit = Number.isFinite(limitRaw) ? Math.max(1, Math.floor(limitRaw)) : 8
    const store = fileIndexStore
    if (!q.trim() || !store) return []
    ensureFileIndexer()?.refreshIfStale(60_000)
    const starred = readStarredFiles()
    const hits = searchKnowledgeBase(
      (qq, pool) =>
        store.search(qq, { limit: pool }).hits.map((h) => ({
          path: h.path,
          name: h.name,
          ext: h.ext,
          snippetText: (h.snippet ?? []).map((part) => part.text).join(''),
        })),
      q,
      starred,
      Math.min(limit, 20),
    )
    return hits
  })

  ipcMain.handle('kb:read', async (_event, raw: unknown): Promise<unknown> => {
    const req = (raw && typeof raw === 'object' ? raw : {}) as {
      path?: unknown
      offset?: unknown
    }
    const path = typeof req.path === 'string' ? req.path : ''
    const offsetRaw = Number(req.offset)
    const offset = Number.isFinite(offsetRaw) ? Math.floor(offsetRaw) : 0
    if (!path || !readStarredFiles().includes(path)) {
      throw new Error('path is not in the knowledge base')
    }
    return readKnowledgeFilePage(path, offset)
  })

  // an @ mention attaches a corpus file: the attachment reads need it in the ledger
  ipcMain.handle('kb:grant-mention', (event, path: unknown): boolean => {
    if (typeof path !== 'string' || !readStarredFiles().includes(path)) return false
    sharedPathGrants().grant(event.sender.id, [path])
    return true
  })

  ipcMain.handle('kb:create-document', async (_event, raw: unknown): Promise<unknown> => {
    const req = parseKbCreateRequest(raw)
    return createKnowledgeDocument(
      {
        dir: defaultSaveDir,
        uniquePath: uniquePathIn,
        sanitizeBase: sanitizeFileBase,
        writeText: (path, text) => atomicWriteFile(path, Buffer.from(text, 'utf8')),
        markdownToDocx: async (markdown, out) => {
          await createFileViaCli(bundledCliRunner(), {
            type: 'docx',
            input: { name: 'content.md', content: markdown },
            out,
          })
        },
        recordRecent: recordRecentFile,
      },
      req,
    )
  })

  // Export the knowledge-base Ask conversations: one JSON, or every thread as
  // a DeepSeek-style ZIP. Read directly from project-store so the full transcript
  // is exported, not just the 200 messages the panel loads for display.
  let kbExportStore: ProjectStore | null = null
  ipcMain.handle(
    'kb:export-chats',
    async (event, raw: unknown): Promise<{ path: string; name: string } | null> => {
      const req = (raw && typeof raw === 'object' ? raw : {}) as {
        mode?: unknown
        chatId?: unknown
      }
      const all = req.mode === 'all'
      const chatId = typeof req.chatId === 'string' && req.chatId ? req.chatId : 'kb-ask'
      kbExportStore ??= new ProjectStore(app.getPath('userData'))
      const store = kbExportStore
      store.ensureDefaultProject()
      const metas = store
        .listChats('default')
        .filter((m) => m.chatId === 'kb-ask' || m.chatId.startsWith('kb-ask-'))
      if (!metas.length) return null
      const parent = BrowserWindow.fromWebContents(event.sender) ?? shellWindow
      const exportedAt = new Date().toISOString()
      const labelOf = (id: string, first?: string): string =>
        (first ?? '').replace(/\s+/g, ' ').trim().slice(0, 60) || id

      if (all) {
        const conversations = metas.map((meta) => ({
          chatId: meta.chatId,
          title: labelOf(meta.chatId, meta.firstQuestion),
          updatedAt: meta.updatedAt,
          messages: store.loadChat('default', meta.chatId, 10_000),
        }))
        const picked = await showSaveDialogWithMemory(
          dialog,
          parent,
          {
            defaultPath: join(
              defaultSaveDir(),
              `genoffice-kb-conversations-${timestampStamp(exportedAt)}.zip`,
            ),
            filters: [{ name: 'ZIP', extensions: ['zip'] }],
          },
          defaultSaveDir,
        )
        if (picked.canceled || !picked.filePath) return null
        const buffer = await buildConversationsZip({
          projectId: 'default',
          conversations,
          exportedAt,
        })
        await atomicWriteFile(picked.filePath, buffer)
        return { path: picked.filePath, name: basename(picked.filePath) }
      }

      const meta = metas.find((m) => m.chatId === chatId)
      if (!meta) return null
      const title = labelOf(meta.chatId, meta.firstQuestion)
      const picked = await showSaveDialogWithMemory(
        dialog,
        parent,
        {
          defaultPath: join(defaultSaveDir(), `${safeExportBase(title, meta.chatId)}.json`),
          filters: [{ name: 'JSON', extensions: ['json'] }],
        },
        defaultSaveDir,
      )
      if (picked.canceled || !picked.filePath) return null
      const payload = buildConversationExport({
        projectId: 'default',
        chatId: meta.chatId,
        title,
        updatedAt: meta.updatedAt,
        messages: store.loadChat('default', meta.chatId, 10_000),
        exportedAt,
      })
      await atomicWriteFile(
        picked.filePath,
        Buffer.from(`${JSON.stringify(payload, null, 2)}\n`, 'utf8'),
      )
      return { path: picked.filePath, name: basename(picked.filePath) }
    },
  )

  // Ask AI building files: the bundled CLI, confined to the conversation's
  // work directory, the save folder and the starred files' folders (home-cli.ts)
  const homeCliDeps: HomeCliDeps = {
    runner: bundledCliRunner,
    workRoot: () => join(app.getPath('userData'), 'ask-ai-work'),
    outDir: defaultSaveDir,
    sourcePaths: readStarredFiles,
    recordRecent: recordRecentFile,
  }
  ipcMain.handle('kb:cli-context', (_event, sessionId: unknown): unknown =>
    homeCliContext(homeCliDeps, typeof sessionId === 'string' ? sessionId : ''),
  )
  ipcMain.handle('kb:run-cli', async (_event, raw: unknown): Promise<unknown> => {
    const req = (raw && typeof raw === 'object' ? raw : {}) as {
      sessionId?: unknown
      args?: unknown
      files?: unknown
      sources?: unknown
    }
    return runHomeCli(homeCliDeps, typeof req.sessionId === 'string' ? req.sessionId : '', {
      args: Array.isArray(req.args) ? (req.args as string[]) : [],
      files: Array.isArray(req.files) ? (req.files as { name: string; content: string }[]) : [],
      sources: Array.isArray(req.sources) ? (req.sources as string[]) : [],
    })
  })

  ipcMain.handle(
    HOME_CHANNELS.rerankSearch,
    async (_event, raw: unknown): Promise<FileSearchRerank | null> => {
      const settings = readFileSearchSettings()
      if (!settings.rerank) return null
      const query = (raw && typeof raw === 'object' ? raw : {}) as { q?: unknown; paths?: unknown }
      const q = typeof query.q === 'string' ? query.q.trim().slice(0, 200) : ''
      const paths = Array.isArray(query.paths)
        ? query.paths.filter((p): p is string => typeof p === 'string').slice(0, 20)
        : []
      if (!q || paths.length < 2 || !ensureFileIndexer() || !fileIndexStore) return null
      searchReranker ??= new SearchReranker(fileIndexStore)
      return searchReranker.rerank(q, paths, settings)
    },
  )

  ipcMain.handle(HOME_CHANNELS.getFileSearchSettings, (): FileSearchSettings =>
    readFileSearchSettings(),
  )

  ipcMain.handle(
    HOME_CHANNELS.setFileSearchSettings,
    (_event, patch: unknown): FileSearchSettings => {
      const current = readFileSearchSettings()
      const p = (patch && typeof patch === 'object' ? patch : {}) as Partial<FileSearchSettings>
      const next = normalizeFileSearchSettings({
        ...current,
        ...p,
        keys: { ...current.keys, ...(p.keys ?? {}) },
      })
      writeAppSetting(APP_SETTINGS_PATH(), 'fileSearch', next)
      return next
    },
  )

  ipcMain.handle(HOME_CHANNELS.testFileSearchRerank, (_event, input: unknown) =>
    probeDecision(normalizeFileSearchSettings(input)),
  )

  // Starred files sort by mtime, which requires stat-ing them all first; they are hand-picked and few, so this is fine
  ipcMain.handle(HOME_CHANNELS.starred, async (_event, query: unknown): Promise<RecentPage> => {
    const { offset, limit, ext } = normalizeRecentQuery(query)
    // the Starred view's group pills scope the whole query (totals included)
    const raw = (query && typeof query === 'object' ? query : {}) as { group?: unknown }
    const group = typeof raw.group === 'string' && raw.group ? raw.group : undefined
    const groupOf = readStarredGroupMap()
    const paths = readStarredFiles()
    const scoped = group ? paths.filter((p) => groupOf.get(p) === group) : paths
    const all = (await statEntries(scoped))
      .sort((a, b) => b.mtimeMs - a.mtimeMs)
      .map((entry) => {
        const g = groupOf.get(entry.path)
        return g ? { ...entry, group: g } : entry
      })
    const filtered = ext ? all.filter((entry) => matchesExtFamily(entry.ext, ext)) : all
    return {
      entries: limit === 0 ? [] : filtered.slice(offset, offset + limit),
      total: filtered.length,
      totalAll: all.length,
    }
  })

  ipcMain.handle(HOME_CHANNELS.starredGroups, (): string[] => readStarredGroups())

  ipcMain.handle(HOME_CHANNELS.setStarredGroup, (_event, paths: unknown, group: unknown) => {
    setStarredGroup(stringPaths(paths), typeof group === 'string' && group ? group : null)
  })

  ipcMain.handle(HOME_CHANNELS.statPaths, (_event, paths: unknown): Promise<RecentEntry[]> =>
    statEntries(capStatPaths(stringPaths(paths))),
  )

  ipcMain.handle(HOME_CHANNELS.toggleStar, (_event, path: unknown) => {
    if (typeof path === 'string') toggleStarredFile(path)
  })

  ipcMain.handle(HOME_CHANNELS.openPath, (event, path: unknown, opts?: unknown) => {
    if (typeof path !== 'string' || !path || path.length > 4096) return 'refused'
    // Renderer-facing open channel: the path must be one the home UI can
    // legitimately show (folder tree, recents, starred, save folder), one
    // beside a document the view has open (wiki links resolve there), or
    // one this view's user physically handed over (OS drop / clipboard
    // file — the drop bridge records those in the shared grant ledger).
    // Without the check the channel is an open-any-file primitive for a
    // compromised renderer; e2e drives it with fixture paths and skips
    // the check.
    if (
      process.env.GENOFFICE_E2E !== '1' &&
      !isRevealablePath(path) &&
      !isBesideOpenDocument(path) &&
      !sharedPathGrants().has(event.sender.id, path)
    )
      return 'refused'
    const requestedPage = parseOpenPage(opts)
    // no grant here: opening is its own authority, and a grant to the calling
    // view would let any view read anything beside a folder root or a recent
    // through files:read without ever opening it
    // "Stay on Home when opening a document" (genoffice#2990): a document opened from the
    // Home page while Home is on screen is added as a tab without switching to it; an
    // explicit deep-link page target overrides background mode so the PDF opens at that page.
    const background =
      requestedPage === undefined &&
      stayOnHomeEnabled() &&
      event.sender === shellWindow?.webContents &&
      tabManager?.homeIsActive() === true
    const opened = openDocumentPath(path, undefined, background)
    fileIndexer?.refresh()
    if (opened) {
      if (requestedPage !== undefined && PDF_RE.test(path)) {
        const tab = tabManager?.findTabByPath(path) ?? findDetachedTabByPath(path)
        if (tab && tab.kind === 'pdf') {
          void gotoTabTarget(tab.webContents, { kind: 'page', page: requestedPage })
        }
      }
      return undefined
    }
    // only a path the view may open is told apart as missing
    return existsSync(path) ? 'refused' : 'missing'
  })

  ipcMain.handle(HOME_CHANNELS.browse, async (event) => {
    const win = BrowserWindow.fromWebContents(event.sender) ?? shellWindow
    if (!win) return
    const result = await showOpenDialogWithMemory(dialog, win, {
      title: tm('dlgOpenTitle'),
      filters: [
        { name: tm('filterSupported'), extensions: OPEN_DIALOG_EXTENSIONS },
        { name: tm('filterWord'), extensions: [...OPENABLE_FAMILIES.docx] },
        { name: tm('filterExcel'), extensions: [...OPENABLE_FAMILIES.xlsx] },
        { name: tm('filterPpt'), extensions: [...OPENABLE_FAMILIES.pptx] },
        { name: tm('filterPdf'), extensions: [...OPENABLE_FAMILIES.pdf] },
        { name: tm('filterMarkdown'), extensions: [...OPENABLE_FAMILIES.md] },
        { name: tm('filterHtml'), extensions: [...OPENABLE_FAMILIES.html] },
        { name: tm('filterWhiteboard'), extensions: ['board', 'whiteboard'] },
        { name: tm('filterVisio'), extensions: [...VISIO_EXTENSIONS] },
      ],
      properties: ['openFile', 'multiSelections'],
    })
    if (!result.canceled) {
      if (result.filePaths.length > 0) {
        // user picked them through the dialog: grant for this view's reads
        sharedPathGrants().grant(event.sender.id, result.filePaths)
        for (const path of result.filePaths) openDocumentPath(path)
      }
    }
  })

  ipcMain.handle(HOME_CHANNELS.newDoc, (_event, opts?: NewFileOpts) => {
    rememberPendingDir('doc', opts)
    newDocTab()
  })

  ipcMain.handle(HOME_CHANNELS.newSheet, (_event, opts?: NewFileOpts) => {
    rememberPendingDir('sheet', opts)
    void newSheetTab()
  })

  ipcMain.handle(HOME_CHANNELS.newSlide, (_event, opts?: NewFileOpts) => {
    rememberPendingDir('slide', opts)
    newSlideTab()
  })

  ipcMain.handle(HOME_CHANNELS.newMarkdown, (_event, opts?: NewFileOpts) => {
    rememberPendingDir('markdown', opts)
    newMarkdownTab()
  })

  ipcMain.handle(HOME_CHANNELS.newWhiteboard, (_event, opts?: NewFileOpts) =>
    newWhiteboardTab(opts),
  )

  ipcMain.handle(HOME_CHANNELS.newHtml, (_event, opts?: NewFileOpts) => {
    rememberPendingDir('html', opts)
    newHtmlTab()
  })

  ipcMain.handle(HOME_CHANNELS.newPdf, (_event, opts?: NewFileOpts) => {
    rememberPendingDir('pdf', opts)
    void newPdfTab()
  })

  ipcMain.handle(HOME_CHANNELS.removeRecent, (_event, paths: unknown) => {
    const list = stringPaths(paths)
    removeRecentFiles(list)
    // an unavailable entry's star must go with it, or the Starred view keeps
    // a dead dimmed row the recents list no longer shows
    removeStarredFiles(list.filter((p) => !existsSync(p)))
  })

  // Bulk unstar from the Starred view: every row there is a favorite, so the
  // selection action is "unstar", not "remove from recents" — removeRecent
  // keeps existing files' stars on purpose, which made the Starred view's
  // bulk removal a no-op for anything still on disk
  // "Star all files in this folder" (genoffice#3167): the documents the folder's table
  // lists (its own files, not its subfolders'), so Ask AI can answer from them
  ipcMain.handle(HOME_CHANNELS.starFolderFiles, (_event, dir: unknown): number => {
    if (!insideRoot(dir)) return 0
    return addStarredFiles(listFolder(dir, new Set()).files.map((file) => file.path))
  })

  ipcMain.handle(HOME_CHANNELS.unstarPaths, (_event, paths: unknown) => {
    removeStarredFiles(stringPaths(paths))
  })

  ipcMain.handle(HOME_CHANNELS.revealPath, (_event, path: unknown) => {
    if (typeof path === 'string' && isRevealablePath(path) && existsSync(path))
      shell.showItemInFolder(path)
  })

  ipcMain.handle(
    HOME_CHANNELS.renameFile,
    (_event, path: unknown, newName: unknown): RenameResult => {
      if (typeof path !== 'string' || typeof newName !== 'string')
        return { ok: false, error: tm('errBadArgs') }
      // Validate the raw name before trimming: trimming first would
      // silently turn "report " into "report" and make the
      // trailing-space gate in isValidRenameName unreachable. Reject
      // with the localized gate instead of renaming to a different
      // name than requested.
      if (!isValidRawRenameName(newName)) return { ok: false, error: tm('errBadName') }
      if (!renameStaysInApp(path, newName.trim()))
        return { ok: false, error: tm('errBadExtension') }
      if (!isUserVisibleFile(path, fileTargetSources()))
        return { ok: false, error: tm('errBadArgs') }
      const name = newName.trim()
      if (!existsSync(path)) return { ok: false, error: tm('errMissing') }
      const target = join(dirname(path), name)
      if (target === path) return { ok: true, path }
      // A case-only rename (Report.pdf -> report.pdf) hits the source itself on
      // case-insensitive filesystems; only a genuinely different file blocks.
      if (existsSync(target) && !isSameFile(path, target)) {
        return { ok: false, error: tm('errExists') }
      }
      try {
        renameSync(path, target)
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : tm('errRenameFailed') }
      }
      afterFileMoved(path, target)
      return { ok: true, path: target }
    },
  )

  ipcMain.handle(HOME_CHANNELS.duplicateFile, async (_event, path: unknown) => {
    if (typeof path !== 'string' || !existsSync(path)) return
    if (!isUserVisibleFile(path, fileTargetSources())) return
    await duplicateFile(path)
  })

  ipcMain.handle(HOME_CHANNELS.deleteFiles, async (_event, paths: unknown) => {
    const targets = fileTargetSources()
    // a missing path still passes so the ghost recent/star entry gets cleaned up
    const list = stringPaths(paths).filter(
      (p) => isUserVisibleFile(p, targets) && statMaybeFile(p)?.isFile() !== false,
    )
    for (const p of list) {
      try {
        await shell.trashItem(p)
      } catch {
        // file already gone or trash unavailable; still drop it from the list
      }
    }
    removeRecentFiles(list)
    // the files were deliberately destroyed — stars must not survive as ghosts
    removeStarredFiles(list)
  })

  ipcMain.handle(HOME_CHANNELS.openTrash, async () => {
    await openTrash()
  })

  ipcMain.handle(HOME_CHANNELS.openHelp, () => {
    tabManager?.openHelpTab()
  })
  ipcMain.handle(HOME_CHANNELS.getLanguage, (): Lang => currentLang())

  ipcMain.handle(HOME_CHANNELS.setLanguage, (_event, lang: unknown) => {
    if (!isLang(lang) || lang === currentLang()) return
    persistLang(lang)
    // the switcher lives on the home page, so the home menu is the active one
    buildHomeMenu()
    installDockMenu()
    installBackToHomeItems()
    for (const wc of webContents.getAllWebContents()) {
      wc.send('app:language-changed', lang)
      wc.send(MEASUREMENT_UNIT_CHANNELS.changed, measurementUnitState())
    }
  })

  ipcMain.handle(HOME_CHANNELS.getUpdateChannel, (): UpdateChannel => currentUpdateChannel())

  ipcMain.handle(HOME_CHANNELS.setUpdateChannel, (_event, channel: unknown) => {
    if (!isUpdateChannel(channel) || channel === currentUpdateChannel()) return
    cachedUpdateChannel = channel
    writeAppSetting(APP_SETTINGS_PATH(), 'updateChannel', channel)
    applyUpdateChannel(channel)
  })

  ipcMain.handle(HOME_CHANNELS.getAutoUpdateCheck, () => autoUpdateCheckEnabled())

  ipcMain.handle(HOME_CHANNELS.setAutoUpdateCheck, (_event, on: unknown) => {
    if (typeof on !== 'boolean') return
    writeAppSetting(APP_SETTINGS_PATH(), 'autoUpdateCheck', on)
    cachedAutoUpdateCheck = on
  })

  ipcMain.handle(HOME_CHANNELS.getSilentInstallUpdate, () => silentInstallUpdateEnabled())

  ipcMain.handle(HOME_CHANNELS.setSilentInstallUpdate, (_event, on: unknown) => {
    if (typeof on !== 'boolean') return
    writeAppSetting(APP_SETTINGS_PATH(), 'silentInstallUpdate', on)
    cachedSilentInstallUpdate = on
  })

  ipcMain.handle(
    HOME_CHANNELS.onboardingSeen,
    (): boolean => readAppSettings(APP_SETTINGS_PATH()).onboardingSeen === true,
  )

  ipcMain.handle(HOME_CHANNELS.setOnboardingSeen, (): boolean => {
    try {
      writeAppSetting(APP_SETTINGS_PATH(), 'onboardingSeen', true)
      return true
    } catch {
      return false
    }
  })

  // the update card waits while the first-run guide is on screen
  ipcMain.handle(HOME_CHANNELS.setOnboardingOnScreen, (_event, onScreen: unknown): void => {
    holdUpdateWindow(onScreen === true)
  })

  ipcMain.handle(HOME_CHANNELS.getTheme, (): UiTheme => currentTheme())
  // editor tabs ask via the app-wide channel (symmetric with app:get-language)
  ipcMain.handle('app:get-theme', (): UiTheme => currentTheme())

  ipcMain.handle(HOME_CHANNELS.setTheme, (_event, theme: unknown) => {
    if (theme !== 'light' && theme !== 'dark' && theme !== 'system') return
    if (theme === currentTheme()) return
    cachedTheme = theme
    writeAppSetting(APP_SETTINGS_PATH(), 'theme', theme)
    nativeTheme.themeSource = theme
    refreshTitleBarOverlay()
    for (const wc of webContents.getAllWebContents()) wc.send('app:theme-changed', theme)
  })

  ipcMain.handle(HOME_CHANNELS.getDocumentTheme, (): DocTheme => currentDocTheme())
  // editor tabs ask via the app-wide channel (symmetric with app:get-theme)
  ipcMain.handle('app:get-document-theme', (): DocTheme => currentDocTheme())

  // measurement units (Settings ▸ General): one preference for every editor's
  // rulers and length fields; unset follows the UI language as it did before
  // the setting existed (inches for English, centimeters elsewhere)
  const measurementUnitState = (): MeasurementUnitState => {
    const saved = readAppSettings(APP_SETTINGS_PATH()).measurementUnit
    if (isMeasurementUnit(saved)) return { unit: saved, explicit: true }
    return { unit: defaultMeasurementUnit(currentLang()), explicit: false }
  }
  ipcMain.handle(MEASUREMENT_UNIT_CHANNELS.get, (): MeasurementUnitState => measurementUnitState())
  ipcMain.handle(MEASUREMENT_UNIT_CHANNELS.set, (_event, unit: unknown): MeasurementUnitState => {
    if (unit !== null && !isMeasurementUnit(unit)) return measurementUnitState()
    writeAppSetting(APP_SETTINGS_PATH(), 'measurementUnit', unit)
    const state = measurementUnitState()
    for (const wc of webContents.getAllWebContents()) {
      if (!wc.isDestroyed()) wc.send(MEASUREMENT_UNIT_CHANNELS.changed, state)
    }
    return state
  })

  ipcMain.handle(HOME_CHANNELS.setDocumentTheme, (_event, theme: unknown) => {
    if (theme !== 'light' && theme !== 'dark' && theme !== 'follow') return
    if (theme === currentDocTheme()) return
    cachedDocTheme = theme
    writeAppSetting(APP_SETTINGS_PATH(), 'documentTheme', theme)
    // the native theme is untouched — only the editors' canvas/paper follows this
    for (const wc of webContents.getAllWebContents()) wc.send('app:document-theme-changed', theme)
  })

  // comment / tracked-change author (Word: Options → General → User name);
  // the editor mains resolve the same key via configuredAuthorName
  const authorNameSetting = (): AuthorNameSetting => ({
    value: readAuthorNameSetting(APP_SETTINGS_PATH()),
    fallback: systemAuthorName(),
  })
  ipcMain.handle(HOME_CHANNELS.getAuthorName, (): AuthorNameSetting => authorNameSetting())
  ipcMain.handle('app:get-author-name', (): string => {
    const { value, fallback } = authorNameSetting()
    return value || fallback
  })
  ipcMain.handle(HOME_CHANNELS.setAuthorName, (_event, raw: unknown): AuthorNameSetting => {
    const value = sanitizeAuthorName(raw)
    if (value !== readAuthorNameSetting(APP_SETTINGS_PATH())) {
      writeAppSetting(APP_SETTINGS_PATH(), AUTHOR_NAME_KEY, value)
      const effective = value || systemAuthorName()
      for (const wc of webContents.getAllWebContents())
        wc.send('app:author-name-changed', effective)
    }
    return authorNameSetting()
  })

  ipcMain.handle(HOME_CHANNELS.getLegacyImportPrompt, (): boolean =>
    readLegacyImportPrompt(APP_SETTINGS_PATH()),
  )
  ipcMain.handle(HOME_CHANNELS.setLegacyImportPrompt, (_event, prompt: unknown): boolean => {
    writeLegacyImportPrompt(APP_SETTINGS_PATH(), prompt !== false)
    return readLegacyImportPrompt(APP_SETTINGS_PATH())
  })
  ipcMain.handle(HOME_CHANNELS.getPdfDefaultZoom, () => readPdfDefaultZoom(APP_SETTINGS_PATH()))
  ipcMain.handle(HOME_CHANNELS.setPdfDefaultZoom, (_event, zoom: unknown) => {
    writePdfDefaultZoom(APP_SETTINGS_PATH(), sanitizePdfDefaultZoom(zoom))
    return readPdfDefaultZoom(APP_SETTINGS_PATH())
  })

  ipcMain.handle(HOME_CHANNELS.getAutoSaveDefault, (): AutoSaveDefault => currentAutoSaveDefault())
  ipcMain.handle('app:get-auto-save-default', (): AutoSaveDefault => currentAutoSaveDefault())

  ipcMain.handle(HOME_CHANNELS.setAutoSaveDefault, (_event, on: unknown) => {
    if (typeof on !== 'boolean') return
    if (on === currentAutoSaveDefault().on) return
    const next: AutoSaveDefault = { on, updatedAt: Date.now() }
    cachedAutoSaveDefault = next
    writeAppSettings(APP_SETTINGS_PATH(), {
      autoSaveDefault: next.on,
      autoSaveDefaultUpdatedAt: next.updatedAt,
    })
    for (const wc of webContents.getAllWebContents()) wc.send('app:auto-save-default-changed', next)
  })

  ipcMain.handle(HOME_CHANNELS.getCsvImportLimit, (): number => currentCsvImportLimitMb())
  ipcMain.handle('app:get-csv-import-limit', (): number => currentCsvImportLimitMb())
  ipcMain.handle(HOME_CHANNELS.setCsvImportLimit, (_event, mb: unknown) => {
    if (typeof mb !== 'number' || !Number.isInteger(mb)) return
    if (!CSV_IMPORT_LIMIT_CHOICES_MB.includes(mb as (typeof CSV_IMPORT_LIMIT_CHOICES_MB)[number])) {
      return
    }
    if (mb === currentCsvImportLimitMb()) return
    writeAppSettings(APP_SETTINGS_PATH(), { csvImportLimitMb: mb })
    setDelimitedImportLimit(mb * 1024 * 1024)
  })

  ipcMain.handle(HOME_CHANNELS.getTabSleepEnabled, () => tabSleepEnabled())
  ipcMain.handle(HOME_CHANNELS.setTabSleepEnabled, (_event, on: unknown) => {
    if (typeof on !== 'boolean') return
    cachedTabSleepEnabled = on
    writeAppSettings(APP_SETTINGS_PATH(), { tabSleepEnabled: on })
  })

  ipcMain.handle(HOME_CHANNELS.getStayOnHome, () => stayOnHomeEnabled())
  ipcMain.handle(HOME_CHANNELS.setStayOnHome, (_event, on: unknown) => {
    if (typeof on !== 'boolean') return
    cachedStayOnHome = on
    writeAppSettings(APP_SETTINGS_PATH(), { stayOnHomeWhenOpening: on })
  })

  ipcMain.handle(HOME_CHANNELS.getRestoreLastSession, () =>
    restoreLastSessionEnabled(readAppSettings(APP_SETTINGS_PATH())),
  )
  ipcMain.handle(HOME_CHANNELS.setRestoreLastSession, (_event, on: unknown) => {
    if (typeof on !== 'boolean') return
    // turning it off forgets the stored paths instead of keeping them around
    writeAppSettings(APP_SETTINGS_PATH(), {
      [RESTORE_LAST_SESSION_KEY]: on,
      ...(on
        ? {}
        : {
            [LAST_SESSION_DOCUMENTS_KEY]: undefined,
            [LAST_SESSION_RESTORE_IN_FLIGHT_KEY]: undefined,
            [LAST_SESSION_RESTORE_FAILURES_KEY]: undefined,
          }),
    })
  })

  ipcMain.handle(HOME_CHANNELS.getExcludedFolders, () => excludedFolderPaths())
  ipcMain.handle(HOME_CHANNELS.setExcludedFolders, (_event, paths: unknown) => {
    const next = normalizeExcludedFolders(Array.isArray(paths) ? paths : [])
    // the key carries the list; an empty exclusion clears it entirely
    writeAppSettings(APP_SETTINGS_PATH(), {
      ...(next.length > 0
        ? { [EXCLUDED_FOLDERS_KEY]: next }
        : { [EXCLUDED_FOLDERS_KEY]: undefined }),
    })
    // the surfaces re-read the list on their next pass; the watchers, the
    // search index and File > Open Recent re-decide now
    ensureFolderWatchers()
    fileIndexer?.refresh()
    buildDocsMenu()
    return next
  })
  ipcMain.handle(HOME_CHANNELS.pickExcludedFolder, async (event) => {
    const win = BrowserWindow.fromWebContents(event.sender) ?? shellWindow
    if (!win) return null
    // no custom title: the OS's own localized "Select Folder" wording
    const result = await showOpenDialogWithMemory(dialog, win, {
      properties: ['openDirectory', 'createDirectory'],
    })
    return result.canceled || result.filePaths.length === 0 ? null : result.filePaths[0]!
  })

  ipcMain.handle(HOME_CHANNELS.getMcpStatus, () => mcpStatus())

  ipcMain.handle(HOME_CHANNELS.setMcpSettings, async (_event, patch: unknown) => {
    if (!patch || typeof patch !== 'object') return mcpStatus()
    const request = patch as {
      enabled?: unknown
      port?: unknown
      background?: unknown
      logging?: unknown
    }
    const current = currentMcpSettings()
    const enabled = typeof request.enabled === 'boolean' ? request.enabled : current.enabled
    const port =
      typeof request.port === 'number' &&
      Number.isInteger(request.port) &&
      request.port > 0 &&
      request.port < 65536
        ? request.port
        : current.port
    const background =
      typeof request.background === 'boolean' ? request.background : current.background
    const logging = typeof request.logging === 'boolean' ? request.logging : current.logging
    writeAppSettings(APP_SETTINGS_PATH(), {
      mcpEnabled: enabled,
      mcpPort: port,
      mcpBackground: background,
      mcpLogging: logging,
    })
    try {
      return await applyMcpSettings({ enabled, port, background, logging })
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error)
      return { ...mcpStatus(), error: message }
    }
  })

  ipcMain.handle(HOME_CHANNELS.getMcpLogs, () => getMcpRecentLogs())

  ipcMain.handle(HOME_CHANNELS.clearMcpLogs, () => {
    clearMcpLogs()
  })

  ipcMain.handle(HOME_CHANNELS.openMcpLogFile, () => {
    revealMcpLogFile()
    const logPath = mcpLogFilePath()
    if (logPath) shell.showItemInFolder(logPath)
  })

  ipcMain.handle(HOME_CHANNELS.getAnalyticsEnabled, (): boolean => analyticsEnabled())

  ipcMain.handle(HOME_CHANNELS.setAnalyticsEnabled, (_event, enabled: unknown): boolean => {
    if (typeof enabled !== 'boolean') return false
    return persistAnalyticsPreference(enabled)
  })

  ipcMain.handle(HOME_CHANNELS.getAiPanelPrefs, (): AiPanelPrefs => currentAiPanelPrefs())
  ipcMain.handle('app:get-ai-panel-prefs', (): AiPanelPrefs => currentAiPanelPrefs())

  const setAiPanelPrefs = (patch: unknown): AiPanelPrefs => {
    const prev = currentAiPanelPrefs()
    const raw =
      patch !== null && typeof patch === 'object' ? (patch as Record<string, unknown>) : {}
    // unknown/malformed fields fall back to the previous value, not the default
    const next = normalizeAiPanelPrefs({
      side: raw.side === 'left' || raw.side === 'right' ? raw.side : prev.side,
      fontSize: 'fontSize' in raw ? raw.fontSize : prev.fontSize,
      customFontSize: 'customFontSize' in raw ? raw.customFontSize : prev.customFontSize,
      spellcheck: 'spellcheck' in raw ? raw.spellcheck : prev.spellcheck,
      openInNewDocs: 'openInNewDocs' in raw ? raw.openInNewDocs : prev.openInNewDocs,
      showAiSidebar: 'showAiSidebar' in raw ? raw.showAiSidebar : prev.showAiSidebar,
      showAiAskTrigger: 'showAiAskTrigger' in raw ? raw.showAiAskTrigger : prev.showAiAskTrigger,
      replyStyle: 'replyStyle' in raw ? raw.replyStyle : prev.replyStyle,
    })
    if (sameAiPanelPrefs(next, prev)) return prev
    cachedAiPanelPrefs = next
    writeAppSettings(APP_SETTINGS_PATH(), {
      aiPanelSide: next.side,
      aiPanelFontSize: next.fontSize,
      aiPanelCustomFontSize: next.customFontSize,
      aiPanelSpellcheck: next.spellcheck,
      aiPanelOpenInNewDocs: next.openInNewDocs,
      aiPanelShowSidebar: next.showAiSidebar,
      aiPanelShowAskTrigger: next.showAiAskTrigger,
      aiPanelReplyStyle: next.replyStyle,
    })
    for (const wc of webContents.getAllWebContents()) wc.send('app:ai-panel-prefs-changed', next)
    return next
  }
  ipcMain.handle(HOME_CHANNELS.setAiPanelPrefs, (_event, patch) => setAiPanelPrefs(patch))
  ipcMain.handle('app:set-ai-panel-prefs', (_event, patch) => setAiPanelPrefs(patch))

  // effective folder where new/untitled files land; the editor mains resolve
  // the same setting themselves (configuredDefaultSaveDir via docs' defaultSaveDir)
  // ── folder tree over the default save folder ──
  const folderErrors = (): FolderErrors => ({
    badArgs: tm('errBadArgs'),
    badName: tm('errBadName'),
    missing: tm('errMissing'),
    exists: tm('errExists'),
    failed: tm('errRenameFailed'),
  })
  const insideRoot = (path: unknown): path is string =>
    typeof path === 'string' && insideAnyRoot(path)
  const isRoot = (path: string) => isAnyRoot(path)

  ipcMain.handle(HOME_CHANNELS.folderRoots, (): FolderRoot[] => {
    // describeRoot creates a missing save folder, so its watcher has something to attach to
    const roots = [describeRoot(defaultSaveDir()), ...extraFolderRoots().map(describeExtraRoot)]
    ensureFolderWatchers()
    return roots
  })

  // an added folder joins the tree where it is: nothing on disk is created, copied or moved
  const addFolderRoot = (path: string): FolderRoot | null => {
    const extras = withExtraRoot(extraFolderRoots(), defaultSaveDir(), path)
    if (!extras) return null
    writeAppSetting(APP_SETTINGS_PATH(), FOLDER_ROOTS_KEY, extras)
    ensureFolderWatchers()
    fileIndexer?.refresh()
    return describeExtraRoot(path)
  }

  ipcMain.handle(HOME_CHANNELS.addFolderRoot, async (): Promise<FolderRoot | null> => {
    const result = await showOpenDialogWithMemory(dialog, shellWindow, {
      title: tm('dlgAddFolderRoot'),
      properties: ['openDirectory'],
    })
    const picked = result.filePaths[0]
    if (result.canceled || !picked) return null
    if (!describeExtraRoot(picked).readable) {
      showErrorDialog(shellWindow, tm('errFolderRootUnusable'), picked)
      return null
    }
    return addFolderRoot(picked)
  })

  ipcMain.handle(HOME_CHANNELS.dropFolderRoots, (_event, paths: unknown): FolderRoot[] => {
    const added: FolderRoot[] = []
    const files: string[] = []
    for (const path of stringPaths(paths)) {
      if (!describeExtraRoot(path).readable) {
        files.push(path)
        continue
      }
      const root = addFolderRoot(path)
      if (root) added.push(root)
    }
    if (files.length > 0) handleDroppedFiles(files, droppedFilesDeps())
    return added
  })

  ipcMain.handle(HOME_CHANNELS.removeFolderRoot, (_event, path: unknown) => {
    if (typeof path !== 'string') return
    const extras = withoutExtraRoot(extraFolderRoots(), path)
    writeAppSetting(APP_SETTINGS_PATH(), FOLDER_ROOTS_KEY, extras)
    ensureFolderWatchers()
    fileIndexer?.refresh()
  })

  ipcMain.handle(HOME_CHANNELS.listFolder, (_event, dir: unknown): FolderListing => {
    if (!insideRoot(dir)) return { dir: String(dir), folders: [], files: [] }
    return listFolder(dir, new Set(readStarredFiles()))
  })

  ipcMain.handle(
    HOME_CHANNELS.createFolder,
    (_event, parent: unknown, name: unknown): RenameResult => {
      if (!insideRoot(parent) || typeof name !== 'string')
        return { ok: false, error: tm('errBadArgs') }
      return createFolder(parent, name, folderErrors())
    },
  )

  ipcMain.handle(
    HOME_CHANNELS.renameFolder,
    (_event, dir: unknown, newName: unknown): RenameResult => {
      if (!insideRoot(dir) || isRoot(dir) || typeof newName !== 'string')
        return { ok: false, error: tm('errBadArgs') }
      const filesBefore = trackedFilesUnder(dir)
      const result = renameFolder(dir, newName, folderErrors())
      if (result.ok && result.path && result.path !== dir) {
        afterFolderMoved(dir, result.path, filesBefore)
      }
      return result
    },
  )

  ipcMain.handle(
    HOME_CHANNELS.movePaths,
    async (_event, paths: unknown, targetDir: unknown, policy: unknown): Promise<MoveResult> => {
      const list = stringPaths(paths)
      if (!insideRoot(targetDir)) {
        const error = tm('errBadArgs')
        return { moved: [], conflicts: [], failed: list.map((path) => ({ path, error })) }
      }
      const conflictPolicy: MoveConflictPolicy =
        policy === 'replace' || policy === 'keepBoth' || policy === 'skip' ? policy : 'ask'
      const isDir = (p: string) => {
        try {
          return statSync(p).isDirectory()
        } catch {
          return false
        }
      }
      // files may come from anywhere the UI can show (the Recent list); folders only from inside the tree, never a root itself
      const moveSources = { ...fileTargetSources(), isDirectory: isDir, isAnyRoot }
      const sources = list.filter((p) => isMoveSource(p, moveSources))
      const dirFiles = new Map(sources.filter(isDir).map((p) => [p, trackedFilesUnder(p)]))
      // 'replace' must not destroy data: the displaced target goes to the trash,
      // and everything keyed on its path (recents, stars, chat history) leaves
      // with it so the incoming file does not inherit another document's record
      const displaced: string[] = []
      const result = movePathsInto(sources, targetDir, conflictPolicy, folderErrors(), {
        replaceExisting: (path) => {
          const parked = join(dirname(path), `.genoffice-replaced-${Date.now()}-${basename(path)}`)
          const files = isDir(path) ? trackedFilesUnder(path) : [path]
          renameSync(path, parked)
          return {
            commit: () => {
              displaced.push(parked)
              removeRecentFiles(files)
              removeStarredFiles(files)
              for (const file of files) projectFileRenamed(file, rebasePath(file, path, parked))
            },
            rollback: () => renameSync(parked, path),
          }
        },
      })
      for (const parked of displaced) {
        try {
          await shell.trashItem(parked)
        } catch {
          rmSync(parked, { recursive: true, force: true })
        }
      }
      for (const { from, to } of result.moved) {
        const files = dirFiles.get(from)
        if (files) afterFolderMoved(from, to, files)
        else afterFileMoved(from, to)
      }
      return result
    },
  )

  ipcMain.handle(HOME_CHANNELS.deleteFolder, async (_event, dir: unknown) => {
    if (!insideRoot(dir) || isRoot(dir)) return
    const files = trackedFilesUnder(dir)
    try {
      await shell.trashItem(dir)
    } catch {
      return
    }
    removeRecentFiles(files)
    removeStarredFiles(files)
  })

  ipcMain.handle(HOME_CHANNELS.getDefaultSaveDir, (): string => defaultSaveDir())

  const defaultApp = createDefaultAppService({
    platform: process.platform,
    packaged: app.isPackaged,
    exePath: app.getPath('exe'),
    run: execFileRunner,
    openExternal: (url) => shell.openExternal(url),
  })
  ipcMain.handle(HOME_CHANNELS.getDefaultAppStatus, () => defaultApp.status())
  ipcMain.handle(HOME_CHANNELS.setDefaultApp, () => defaultApp.set())

  ipcMain.handle(HOME_CHANNELS.pickDefaultSaveDir, async (): Promise<string | null> => {
    const result = await showOpenDialogWithMemory(dialog, shellWindow, {
      title: tm('dlgPickSaveDir'),
      defaultPath: defaultSaveDir(),
      properties: ['openDirectory', 'createDirectory'],
    })
    const picked = result.filePaths[0]
    if (result.canceled || !picked) return null
    if (!isUsableSaveDir(picked)) {
      showErrorDialog(shellWindow, tm('errSaveDirUnusable'), picked)
      return null
    }
    writeAppSetting(APP_SETTINGS_PATH(), DEFAULT_SAVE_DIR_KEY, picked)
    ensureFolderWatchers()
    return picked
  })

  ipcMain.handle(HOME_CHANNELS.openGenTeam, () => {
    shell.openExternal(GENTEAM_URL).catch(() => {
      // no browser handler available; nothing actionable for the user here
    })
  })

  ipcMain.handle(HOME_CHANNELS.openCreditUsage, () => {
    shell.openExternal(CREDIT_USAGE_URL).catch(() => {
      // no browser handler available; nothing actionable for the user here
    })
  })

  ipcMain.handle(HOME_CHANNELS.openGitHubRepo, () => {
    shell.openExternal(GITHUB_REPO_URL).catch(() => {
      // no browser handler available; nothing actionable for the user here
    })
  })

  ipcMain.handle(HOME_CHANNELS.githubStars, () => fetchGithubStars())

  // returning true also counts as "shown": the renderer displays it
  // unconditionally, so no separate mark-shown round-trip is needed
  ipcMain.handle(HOME_CHANNELS.starPromptShouldShow, (): StarPromptShow => {
    if (starPromptSessionGrant) return starPromptSessionGrant
    const now = Date.now()
    const state = readStarPrompt()
    const docOpens = state.docOpens ?? 0
    // dev preview of the card without waiting out the value thresholds
    // (same pattern as GENOFFICE_FAKE_UPDATE); nothing is recorded
    if (!app.isPackaged && process.env.GENOFFICE_FORCE_STAR_PROMPT) return { show: true, docOpens }
    const grant = (): StarPromptShow => {
      writeStarPrompt(withShown(state, now))
      starPromptSessionGrant = { show: true, docOpens }
      return starPromptSessionGrant
    }
    // first launch after an upgrade: skip the value gates once for a
    // never-prompted user (they are a proven repeat user already)
    if (upgradeStarPromptPending) {
      upgradeStarPromptPending = false
      if (shouldShowUpgradeStarPrompt(state)) return grant()
    }
    if (!shouldShowStarPrompt(state, now)) return { show: false, docOpens }
    return grant()
  })

  ipcMain.handle(HOME_CHANNELS.starPromptAction, (_event, action: unknown) => {
    if (action !== 'starred' && action !== 'later') return
    // the card was reacted to — drop the session grant so a later query (new
    // shell window on macOS) re-evaluates the real rules (snooze / resolved)
    starPromptSessionGrant = null
    // 'later' needs no write: the display was already counted by the query
    if (action === 'starred') writeStarPrompt(withResolved(readStarPrompt()))
  })

  const cloudProjectsStorePath = () => join(app.getPath('userData'), 'cloud-projects.json')

  ipcMain.handle(HOME_CHANNELS.cloudProjectsCached, () =>
    readCloudProjectsStore(cloudProjectsStorePath()),
  )

  ipcMain.handle(HOME_CHANNELS.cloudProjects, () => syncCloudProjects(cloudProjectsStorePath()))

  ipcMain.handle(HOME_CHANNELS.openCloudProject, (_event, projectUrl: unknown) => {
    const url = cloudProjectExternalUrl(projectUrl)
    if (url) void shell.openExternal(url)
  })
}

function stringPaths(value: unknown): string[] {
  return Array.isArray(value) ? value.filter((p): p is string => typeof p === 'string') : []
}

// electron-vite emits ?asset files under hashed names, which breaks nativeImage's
// automatic `@2x` sibling lookup — attach the retina representation by hand
function loadMenuIcon(path1x: string, path2x: string): NativeImage {
  const icon = nativeImage.createFromPath(path1x)
  icon.addRepresentation({ scaleFactor: 2, buffer: readFileSync(path2x) })
  return icon
}

// loaded once, not on every menu open
interface MenuIconSet {
  docx: NativeImage
  xlsx: NativeImage
  pptx: NativeImage
  pdf: NativeImage
  md: NativeImage
  html: NativeImage
  whiteboard: NativeImage
  home: NativeImage
}
let menuIconCache: MenuIconSet | null = null
function menuIcons(): MenuIconSet {
  menuIconCache ??= {
    docx: loadMenuIcon(menuDocxIcon1x, menuDocxIcon2x),
    xlsx: loadMenuIcon(menuXlsxIcon1x, menuXlsxIcon2x),
    pptx: loadMenuIcon(menuPptxIcon1x, menuPptxIcon2x),
    pdf: loadMenuIcon(menuPdfIcon1x, menuPdfIcon2x),
    md: loadMenuIcon(menuMdIcon1x, menuMdIcon2x),
    html: loadMenuIcon(menuHtmlIcon1x, menuHtmlIcon2x),
    whiteboard: loadMenuIcon(menuWhiteboardIcon1x, menuWhiteboardIcon2x),
    home: loadMenuIcon(menuHomeIcon1x, menuHomeIcon2x),
  }
  return menuIconCache
}

const TAB_MENU_ICON: Record<TabKind, keyof MenuIconSet> = {
  home: 'home',
  docs: 'docx',
  sheets: 'xlsx',
  slides: 'pptx',
  pdf: 'pdf',
  markdown: 'md',
  html: 'html',
  whiteboard: 'whiteboard',
  help: 'home',
}

// tab views see neither DOM events nor a focus change when the user clicks the
// shell chrome — relay the press so open popovers in documents can dismiss.
// The pressed document must be excluded: it already dismissed (or is opening)
// its own popovers via its local pointerdown listeners, and the async IPC
// round-trip would otherwise close a popover that very press just opened
// (home row menus died this way: pointerdown → broadcast → menu unmounts
// before the click event ever reached the menu item).
function broadcastChromePressed(exclude?: WebContents): void {
  for (const wc of webContents.getAllWebContents()) {
    if (wc !== exclude) wc.send('app:chrome-pressed')
  }
}

/** the shell's tab manager, recreating the shell window when a detached editor outlived it */
function ensureTabManager(): TabManager {
  if (!tabManager) createShellWindow()
  if (!tabManager) throw new Error('the shell window could not be created')
  return tabManager
}

/** "Open in New Window": reparent the tab's live view into a detached editor
 *  window — the document moves as-is, unsaved edits included. */
function detachTabToWindow(id: string): void {
  if (!tabManager) return
  const record = tabManager.detachTab(id)
  if (!record) return
  const win = createDetachedEditorWindow({ ...record, applyMenuFor })
  win.focus()
}

/** Docs' Arrange All: the shell window is a tile only while its active tab is a Docs document */
function arrangeDocsWindows(from: WebContents): void {
  const fromWindow = detachedWindowForWebContents(from.id) ?? shellWindow
  if (!fromWindow || fromWindow.isDestroyed()) return
  let shellShowsDocs = false
  if (tabManager && shellWindow && !shellWindow.isDestroyed()) {
    for (const tab of tabManager.list()) {
      if (tab.kind !== 'docs') continue
      if (tab.active) {
        shellShowsDocs = true
        continue
      }
      tabManager.webContentsForTab(tab.id)
      const record = tabManager.detachTab(tab.id)
      if (record) createDetachedEditorWindow({ ...record, applyMenuFor })
    }
  }
  const windows = [
    ...(shellShowsDocs && shellWindow ? [shellWindow] : []),
    ...detachedWindowsOf('docs'),
  ]
  const ordered = [fromWindow, ...windows.filter((w) => w !== fromWindow)].filter((w) =>
    windows.includes(w),
  )
  if (shellShowsDocs && shellWindow && windows.length > 1)
    shellBoundsBeforeArrange ??= shellWindow.getBounds()
  tileWindows(ordered, screen.getDisplayMatching(fromWindow.getBounds()).workArea, holdDocking)
  fromWindow.focus()
  if (!from.isDestroyed()) from.focus()
}

/** the shell window's place before Arrange All made a tile of it */
let shellBoundsBeforeArrange: Rectangle | null = null

/** the inverse of Arrange All: every detached Docs window becomes a tab of the shell window again */
function gatherDocsWindows(from: WebContents): void {
  const tabs = releaseDetachedOf('docs')
  const manager = ensureTabManager()
  for (const tab of tabs) manager.attachTab(tab)
  const win = shellWindow
  if (!win || win.isDestroyed()) return
  if (shellBoundsBeforeArrange && tabs.length > 0) win.setBounds(shellBoundsBeforeArrange)
  shellBoundsBeforeArrange = null
  const fromTab = from.isDestroyed() ? undefined : manager.tabIdForWebContents(from.id)
  if (fromTab) manager.activateTab(fromTab)
  if (win.isMinimized()) win.restore()
  win.show()
  win.focus()
  if (!from.isDestroyed()) from.focus()
}

/** Tear-off: the tab leaves the strip for a window created under the held
 *  pointer at (x, y); the strip keeps steering it until release. */
function tearOffTabToWindow(id: string, x: number, y: number): boolean {
  if (!tabManager || isTearingOff() || !tabManager.canDetachTab(id)) return false
  const record = tabManager.detachTab(id)
  if (!record) return false
  createDetachedEditorWindow({ ...record, applyMenuFor, tearOffAt: { x, y } })
  return true
}

/** insertion slot the shell strip reported for the current dock preview */
let lastDockIndex: number | undefined

/** Menu-command target for the editors whose menus resolve through the shell
 *  (pdf / markdown / html): the focused detached window of that kind first,
 *  else the shell's active tab of that kind. */
function activeEditorTarget(
  kind: TabKind,
  fromTabs: () => { id: string; webContents: WebContents; filePath?: string } | undefined,
): { id: string; webContents: WebContents; filePath?: string } | undefined {
  const detachedTab = focusedDetachedTab()
  if (detachedTab?.kind === kind) return detachedTab
  return fromTabs()
}
function activePdfTarget() {
  return activeEditorTarget('pdf', () => tabManager?.activePdfTab())
}

/** ⌘W / File > Close targets the focused window: a detached editor closes
 *  itself (its own unsaved-changes guard runs), otherwise the shell's active tab
 *  — the same rule the docs / sheets / slides close hooks follow */
function closeFocusedEditor(): void {
  const focused = BrowserWindow.getFocusedWindow()
  if (focused && focused !== shellWindow && isDetachedEditorWindow(focused)) focused.close()
  else tabManager?.closeActiveTab()
}

/** the window a pdf command's dialogs and progress belong to: the detached
 *  editor hosting the tab when there is one, else the shell */
function pdfHostWindow(tab: { webContents: WebContents } | undefined): BrowserWindow | null {
  if (!tab) return null
  return detachedWindowForWebContents(tab.webContents.id) ?? shellWindow
}
function activeMarkdownTarget() {
  return activeEditorTarget('markdown', () => tabManager?.activeMarkdownTab())
}
function activeHtmlTarget() {
  return activeEditorTarget('html', () => tabManager?.activeHtmlTab())
}

/** files of tabs that were closed, newest last, so "Reopen closed tab" can bring them back */
const recentlyClosed = createRecentlyClosedTracker()

function duplicateFile(path: string): Promise<string | undefined> {
  return duplicateDocumentFile(path, {
    copySuffix: tm('copySuffix'),
    recordRecentFile,
    onError: (error) => showErrorDialog(shellWindow, tm('errDuplicateFailed'), error),
  })
}

/** The shell's side of every entry of the tab menu (see tab-menu.ts for what is offered). */
/**
 * The versions drawer (right gutter beside the document, 2026-12-24
 * redesign): read-only list + diff for the ACTIVE tab's document in the shell
 * chrome. The open/closed flag lives in TabManager (it re-fits the editor
 * view's bounds); the path follows the active tab unless the tab menu pinned
 * an explicit one for this open session.
 */
let versionsDrawerOverridePath: string | null = null
let versionsDrawerRev = 0
function versionsDrawerState(): VersionsDrawerState {
  const tabs = tabManager?.list() ?? []
  // an override whose tab was closed must not keep the drawer pinned to a
  // path outside the tab allow-list (the panel would spin/forbid forever)
  const override =
    versionsDrawerOverridePath !== null &&
    tabs.some((t) => t.filePath === versionsDrawerOverridePath)
      ? versionsDrawerOverridePath
      : null
  return {
    open: !!tabManager?.isVersionsDrawerOpen(),
    path: override ?? tabs.find((t) => t.active)?.filePath ?? null,
    rev: versionsDrawerRev,
  }
}
function broadcastVersionsState(): void {
  if (!shellWindow || shellWindow.isDestroyed()) return
  shellWindow.webContents.send(VERSIONS_CHANNELS.stateChanged, versionsDrawerState())
}

function tabMenuActions(): TabMenuActions {
  const documentAction = (id: string, action: TabDocumentAction) => {
    if (!tabManager) return
    runTabDocumentAction(
      {
        tabs: tabManager,
        savePdf: (contents) => {
          void flushPdfSave(contents)
        },
        savePdfAs: (target) => {
          void savePdfAs(target)
        },
        printPdf: sendPdfPrintRequest,
        saveMarkdown: (contents, mode) => {
          void requestMarkdownSave(contents, mode)
        },
        printMarkdown: sendMarkdownPrintRequest,
        saveHtml: (contents, mode) => {
          void requestHtmlSave(contents, mode)
        },
        printHtml: sendHtmlPrintRequest,
        saveWhiteboard: requestWhiteboardSave,
      },
      id,
      action,
    )
  }
  return {
    save: (id) => documentAction(id, 'save'),
    saveAs: (id) => documentAction(id, 'saveAs'),
    print: (id) => documentAction(id, 'print'),
    // shell versions drawer (2026-12-24 redesign): pin the clicked tab's file
    // and open the right drawer; a tab switch drops the pin afterwards
    versions: (id) => {
      const tab = tabManager?.list().find((t) => t.id === id)
      if (!tab?.filePath) return
      versionsDrawerOverridePath = tab.filePath
      tabManager?.setVersionsDrawer(true)
      broadcastVersionsState()
    },
    openInNewWindow: (id) => detachTabToWindow(id),
    pin: (id, pinned) => tabManager?.setPinned(id, pinned),
    // two windows side by side, each on its own half of the screen the tab is on
    splitBeside: (id) => {
      if (!tabManager || !shellWindow) return
      const record = tabManager.detachTab(id)
      if (!record) return
      const win = createDetachedEditorWindow({ ...record, applyMenuFor })
      const area = screen.getDisplayMatching(shellWindow.getBounds()).workArea
      const half = Math.floor(area.width / 2)
      if (shellWindow.isMaximized()) shellWindow.unmaximize()
      const tile = () => {
        if (!shellWindow || shellWindow.isDestroyed()) return
        shellWindow.setBounds({ x: area.x, y: area.y, width: half, height: area.height })
      }
      // leaving fullscreen is asynchronous (macOS animates it) and restores the
      // pre-fullscreen bounds on completion, which would undo an immediate tile
      if (shellWindow.isFullScreen()) {
        shellWindow.once('leave-full-screen', tile)
        shellWindow.setFullScreen(false)
      } else {
        tile()
      }
      win.setBounds({ x: area.x + half, y: area.y, width: area.width - half, height: area.height })
      win.focus()
    },
    rename: (id) => {
      if (shellWindow && !shellWindow.isDestroyed())
        shellWindow.webContents.send(TABS_CHANNELS.startRename, id)
    },
    duplicate: (path) => {
      void duplicateFile(path).then((target) => {
        if (target) openDocumentPath(target)
      })
    },
    copyText: (text) => clipboard.writeText(text),
    reveal: (path) => shell.showItemInFolder(path),
    openDefault: (path) => {
      // a document tab is a document, never a program; keep it that way for a renamed one
      if (!isProgramFile(path)) void shell.openPath(path)
    },
    move: (id, toIndex) => tabManager?.reorderTab(id, toIndex),
    closeTabs: (ids) => void (tabManager && closeTabsInOrder(tabManager, ids)),
    reopenClosed: () => recentlyClosed.reopenNext(openDocumentPath, existsSync),
  }
}

function registerTabsIpc(): void {
  ipcMain.on(TABS_CHANNELS.chromePressed, (event) => broadcastChromePressed(event.sender))
  ipcMain.handle(TABS_CHANNELS.list, () => tabManager?.list() ?? [])
  ipcMain.handle(TABS_CHANNELS.activate, (_event, id: unknown) => {
    if (typeof id !== 'string' || !id) return
    tabManager?.activateTab(id)
  })
  ipcMain.handle(TABS_CHANNELS.close, (_event, id: unknown) => {
    if (typeof id !== 'string' || !id) return
    return tabManager?.closeTab(id)
  })
  ipcMain.handle(TABS_CHANNELS.reorder, (_event, id: string, toIndex: number) => {
    if (typeof id === 'string' && Number.isInteger(toIndex)) tabManager?.reorderTab(id, toIndex)
  })
  // "all tabs" overflow menu — native popup because the editors' WebContentsView
  // would cover any DOM dropdown the shell renderer draws below the tab strip
  ipcMain.handle(TABS_CHANNELS.showAppMenu, (_event, x: unknown, y: unknown) => {
    if (!shellWindow) return
    Menu.getApplicationMenu()?.popup({
      window: shellWindow,
      ...(typeof x === 'number' && typeof y === 'number'
        ? { x: Math.round(x), y: Math.round(y) }
        : {}),
      // the button that opened it took focus into the tab strip
      callback: () => tabManager?.focusActiveView(),
    })
  })
  ipcMain.handle(TABS_CHANNELS.showMenu, (_event, x: unknown, y: unknown, ids: unknown) => {
    if (!tabManager || !shellWindow) return
    // the tabs the strip has collapsed come first, then the ones still on it
    const groups = tabListGroups(tabManager.list(), parseCollapsedIds(ids))
    const item = (entry: TabListEntry): MenuItemConstructorOptions => ({
      label: entry.label,
      type: 'checkbox',
      checked: entry.checked,
      icon: menuIcons()[TAB_MENU_ICON[entry.kind]],
      click: () => tabManager?.activateTab(entry.id),
    })
    const menu = Menu.buildFromTemplate([
      // a heading says what the first group is; enabled:false so pre-Sonoma
      // macOS / Windows (no 'header' support) degrade to an inert label
      ...(groups.collapsed.length > 0
        ? [{ label: tm('menuTabsNotShown'), type: 'header' as const, enabled: false }]
        : []),
      ...groups.collapsed.map(item),
      ...(groups.collapsed.length > 0 ? [{ type: 'separator' as const }] : []),
      ...groups.shown.map(item),
    ])
    menu.popup({
      window: shellWindow,
      ...(typeof x === 'number' && typeof y === 'number'
        ? { x: Math.round(x), y: Math.round(y) }
        : {}),
    })
  })
  // a tab's hover card; null (or anything that is not a request) takes it down
  ipcMain.on(TABS_CHANNELS.hoverCard, (event, payload: unknown) => {
    if (!shellWindow || shellWindow.isDestroyed() || event.sender !== shellWindow.webContents)
      return
    const request = parseHoverCardRequest(payload)
    const tab = request && tabManager?.list().find((entry) => entry.id === request.id)
    if (!request || !tab) {
      tabHoverCard?.hide()
      return
    }
    tabHoverCard?.show(
      {
        title: tab.title,
        // only where another open tab has the same name
        folder: tabFolderLabels(tabManager?.list() ?? []).get(tab.id),
        lang: htmlLang(currentLang()),
      },
      request,
    )
  })
  ipcMain.handle(TABS_CHANNELS.detach, (_event, id: unknown) => {
    if (typeof id !== 'string' || !tabManager?.canDetachTab(id)) return
    detachTabToWindow(id)
  })
  // drag-to-tear-off: the strip drives the window until the pointer lifts
  ipcMain.handle(TABS_CHANNELS.tearOff, (_event, id: unknown, x: unknown, y: unknown) => {
    if (typeof id !== 'string' || typeof x !== 'number' || typeof y !== 'number') return false
    if (!Number.isFinite(x) || !Number.isFinite(y)) return false
    return tearOffTabToWindow(id, x, y)
  })
  ipcMain.on(TABS_CHANNELS.dragTornWindow, (_event, x: unknown, y: unknown) => {
    if (typeof x === 'number' && typeof y === 'number' && Number.isFinite(x) && Number.isFinite(y))
      dragTornWindow(x, y)
  })
  ipcMain.handle(TABS_CHANNELS.dockTornWindow, (_event, index: unknown) => {
    const tab = takeTornTab()
    if (!tab) return
    ensureTabManager().attachTab(tab, typeof index === 'number' ? index : undefined)
  })
  ipcMain.handle(TABS_CHANNELS.endTornDrag, () => endTornDrag())
  ipcMain.on(TABS_CHANNELS.dockIndex, (_event, index: unknown) => {
    lastDockIndex = typeof index === 'number' && Number.isInteger(index) ? index : undefined
  })
  // per-tab context menu — native for the same reason as the tab list above
  ipcMain.handle(TABS_CHANNELS.showTabMenu, (_event, id: unknown, x: unknown, y: unknown) => {
    if (!tabManager || !shellWindow || typeof id !== 'string') return
    const tab = tabManager.list().find((t) => t.id === id)
    if (!tab || tab.kind === 'home') return
    const template = tabMenuTemplate({
      tab,
      tabs: tabManager.list(),
      canDetach: tabManager.canDetachTab(id),
      fileExists: !!tab.filePath && existsSync(tab.filePath),
      canReopen: recentlyClosed.getEntries().length > 0,
      tm,
      actions: tabMenuActions(),
    })
    Menu.buildFromTemplate(template).popup({
      window: shellWindow,
      ...(typeof x === 'number' && typeof y === 'number'
        ? { x: Math.round(x), y: Math.round(y) }
        : {}),
    })
  })
  // ── version history for ANY tab (shell panel phase 1, 2026-12-24) ──────
  // Read-only list + diff of the git-backed store for the active tab's
  // document, whatever editor app owns it — the entry point the six
  // non-docs apps were missing. The tab model is the path allow-list: a
  // compromised renderer cannot enumerate stores outside open tabs.
  const isTabPath = (path: string): boolean =>
    !!tabManager && tabManager.list().some((t) => t.filePath === path)
  const isChromeSender = (wcId: number): boolean =>
    !!shellWindow && wcId === shellWindow.webContents.id
  ipcMain.handle(VERSIONS_CHANNELS.state, () => versionsDrawerState())
  ipcMain.handle(VERSIONS_CHANNELS.toggle, (event) => {
    if (!isChromeSender(event.sender.id)) return versionsDrawerState()
    const next = !tabManager?.isVersionsDrawerOpen()
    // nothing to version without a document path: stay closed
    if (next && !versionsDrawerState().path) return versionsDrawerState()
    versionsDrawerOverridePath = null
    tabManager?.setVersionsDrawer(next)
    return versionsDrawerState()
  })
  // app ribbon entry (sheets/slides/pdf/markdown/html/whiteboard): the app's
  // preload invokes this with its document path; the tab allow-list is the
  // authorization. Opens the drawer for that document, or refreshes it when
  // already open (rev bump makes the chrome repaint the list).
  ipcMain.handle(VERSIONS_CHANNELS.toggleFor, (event, path: unknown) => {
    if (typeof path !== 'string' || !isTabPath(path)) return versionsDrawerState()
    versionsDrawerOverridePath = path
    versionsDrawerRev += 1
    tabManager?.setVersionsDrawer(true)
    broadcastVersionsState()
    return versionsDrawerState()
  })
  // app ribbon entry without path plumbing (sheets/slides/pdf/html/whiteboard):
  // the sender must be the ACTIVE tab's own editor view (or the shell chrome),
  // so an app can only ask for the document it is showing itself
  ipcMain.handle(VERSIONS_CHANNELS.toggleActive, (event) => {
    const active = tabManager?.list().find((t) => t.active)
    if (!active?.filePath) return versionsDrawerState()
    const viewWcId = tabManager?.activeViewWcId() ?? null
    if (!isChromeSender(event.sender.id) && event.sender.id !== viewWcId) {
      return versionsDrawerState()
    }
    versionsDrawerOverridePath = active.filePath
    versionsDrawerRev += 1
    tabManager?.setVersionsDrawer(true)
    broadcastVersionsState()
    return versionsDrawerState()
  })
  ipcMain.handle(VERSIONS_CHANNELS.close, (event) => {
    if (!isChromeSender(event.sender.id)) return versionsDrawerState()
    versionsDrawerOverridePath = null
    tabManager?.setVersionsDrawer(false)
    return versionsDrawerState()
  })
  // the diff modal lives in shell DOM, which native editor views paint over:
  // hide the active view while a modal is open, restore it on close
  ipcMain.on(VERSIONS_CHANNELS.modal, (event, open: unknown) => {
    if (!isChromeSender(event.sender.id)) return
    tabManager?.setVersionsModalOpen(open === true)
  })
  ipcMain.handle(VERSIONS_CHANNELS.list, (event, path: unknown) => {
    if (!isChromeSender(event.sender.id)) return []
    if (typeof path !== 'string' || !isTabPath(path)) return []
    return listVersions({ userDataDir: app.getPath('userData'), docPath: path })
  })
  ipcMain.handle(
    VERSIONS_CHANNELS.diff,
    async (event, path: unknown, oidA: unknown, oidB: unknown) => {
      if (!isChromeSender(event.sender.id)) return null
      if (typeof path !== 'string' || !isTabPath(path)) return null
      if (typeof oidA !== 'string' || typeof oidB !== 'string') return null
      const userDataDir = app.getPath('userData')
      // only versions of THIS document can be diffed (the blob reader walks
      // any commit's tree otherwise)
      const [okA, okB] = await Promise.all([
        versionExistsInHistory({ userDataDir, docPath: path, oid: oidA }),
        versionExistsInHistory({ userDataDir, docPath: path, oid: oidB }),
      ])
      if (!okA || !okB) return null
      const [bytesA, bytesB] = await Promise.all([
        readVersion({ userDataDir, docPath: path, oid: oidA }),
        readVersion({ userDataDir, docPath: path, oid: oidB }),
      ])
      if (!bytesA || !bytesB) return null
      const format = formatFromPath(path)
      const [textA, textB] = await Promise.all([
        extractText(bytesA, format),
        extractText(bytesB, format),
      ])
      if (textA === null || textB === null) return null
      return {
        ...diffTexts(textA, textB, { ignoreTrailingNumbers: true }),
        contentChanged: !documentsHaveSameContent(bytesA, bytesB),
      }
    },
  )
  // ── unified versions panel (2026-12-24): the drawer is the ONE panel for
  // every file type — status, commit, restore, mirror — not just list+diff.
  // Reactivity: commitVersion reports every real commit through
  // onVersionsCommitted (all app mains run inside this process), and the
  // chrome repaints on a path match; the drawer's 3s status poll is the
  // fallback for a missed broadcast.

  /** disk-text cache for the status poll, (mtimeMs, size) keyed like the docs
   *  pane's BH-J cache: an unchanged file between ticks skips read+extract */
  const diskTextCache = new Map<string, { mtimeNs: bigint; size: bigint; text: string | null }>()
  const DISK_TEXT_CACHE_MAX = 32
  /** HEAD text per (path, headOid): the poll compared against it every tick
   *  and re-inflated + re-extracted the blob each time (docx/xlsx/pptx are
   *  expensive). LRU-bounded like the docs pane's head cache. */
  const headTextCache = new Map<string, string | null>()
  const HEAD_TEXT_CACHE_MAX = 24
  const headTextFor = async (
    userDataDir: string,
    path: string,
    oid: string,
    format: ReturnType<typeof formatFromPath>,
  ): Promise<string | null> => {
    const key = `${path}\u0000${oid}`
    if (headTextCache.has(key)) {
      const hit = headTextCache.get(key)!
      // refresh LRU position
      headTextCache.delete(key)
      headTextCache.set(key, hit)
      return hit
    }
    const bytes = await readVersion({ userDataDir, docPath: path, oid })
    const text = bytes ? await extractText(bytes, format) : null
    headTextCache.set(key, text)
    while (headTextCache.size > HEAD_TEXT_CACHE_MAX) {
      const oldest = headTextCache.keys().next().value
      if (oldest === undefined) break
      headTextCache.delete(oldest)
    }
    return text
  }
  /** last disk-vs-HEAD stat result per path: the status poll is once a
   *  second, extraction + LCS must not rerun while (head, mtime, size) is
   *  unchanged */
  const statusStatsCache = new Map<
    string,
    { headOid: string; mtimeNs: bigint; size: bigint; added?: number; removed?: number }
  >()
  /** last live-buffer stat computation per path: cheap string identity skips
   *  the LCS when the text did not change between ticks */
  const bufferStatsCache = new Map<
    string,
    { headOid: string; liveText: string; added: number; removed: number; equal: boolean }
  >()

  /** the editor view owning a path, for the live-buffer bridge */
  const viewWcIdForPath = (path: string): number | null => {
    const tab = tabManager?.findTabByPath(path)
    return tab && !tab.webContents.isDestroyed() ? tab.webContents.id : null
  }

  const bufferReplyWaiters = new Map<
    string,
    { wcId: number; resolve: (info: VersionsBufferInfo) => void }
  >()
  ipcMain.on(VERSIONS_CHANNELS.bufferReply, (event, reqId: unknown, ...args: unknown[]) => {
    // only the view the request went to (its main frame) may answer it
    if (typeof reqId !== 'string') return
    if (event.senderFrame !== event.sender.mainFrame) return
    const entry = bufferReplyWaiters.get(reqId)
    if (!entry || entry.wcId !== event.sender.id) return
    bufferReplyWaiters.delete(reqId)
    // Every app preload sends the payload as positional arguments
    // `(reqId, bytes, text, dirty, error?)`; accept a single payload object
    // too so a future preload cannot silently reintroduce the 2026-12-24 bug
    // where the bridge reply was misread and always reported clean/empty.
    const first = args[0]
    const positional =
      first === null ||
      first === undefined ||
      first instanceof Uint8Array ||
      first instanceof ArrayBuffer ||
      typeof first === 'string' ||
      typeof first === 'boolean'
    let bytesRaw: unknown
    let textRaw: unknown
    let dirtyRaw: unknown
    let errorRaw: unknown
    let statsRaw: unknown
    if (positional) {
      ;[bytesRaw, textRaw, dirtyRaw, errorRaw, statsRaw] = args
    } else {
      const p = first as {
        bytes?: unknown
        text?: unknown
        dirty?: unknown
        error?: unknown
        stats?: unknown
      }
      bytesRaw = p.bytes
      textRaw = p.text
      dirtyRaw = p.dirty
      errorRaw = p.error
      statsRaw = p.stats
    }
    const bytes =
      bytesRaw instanceof Uint8Array
        ? bytesRaw
        : bytesRaw instanceof ArrayBuffer
          ? new Uint8Array(bytesRaw)
          : null
    let stats: VersionsBufferInfo['stats']
    if (statsRaw && typeof statsRaw === 'object') {
      const s = statsRaw as { added?: unknown; removed?: unknown; equal?: unknown }
      stats = {
        ...(typeof s.added === 'number' && Number.isFinite(s.added) ? { added: s.added } : {}),
        ...(typeof s.removed === 'number' && Number.isFinite(s.removed)
          ? { removed: s.removed }
          : {}),
        ...(typeof s.equal === 'boolean' ? { equal: s.equal } : {}),
      }
    }
    entry.resolve({
      bytes,
      text: typeof textRaw === 'string' ? textRaw : null,
      dirty: dirtyRaw === true,
      ...(typeof errorRaw === 'string' ? { error: errorRaw } : {}),
      ...(stats !== undefined ? { stats } : {}),
    })
  })

  /** ask the owning editor for its live buffer. `purpose` lets the app keep
   *  the 1s poll cheap (stats: dirty + text only) and serialize real bytes
   *  only for a commit/diff (full). null when nobody answers in time. */
  const requestLiveBuffer = (
    path: string,
    purpose: 'stats' | 'diff' | 'commit' = 'commit',
  ): Promise<VersionsBufferInfo | null> => {
    const wcId = viewWcIdForPath(path)
    const wc = wcId !== null ? webContents.fromId(wcId) : null
    if (!wc || wc.isDestroyed()) return Promise.resolve(null)
    const reqId = randomUUID()
    return new Promise((resolve) => {
      // stats are a cheap poll (short timeout so a missing bridge cannot stall
      // the 1s tick); commit/diff may run a real save/serialization and need
      // enough time to finish (a 2s timeout truncated slow sheet saves and
      // made commit read stale disk bytes)
      const waitMs = purpose === 'stats' ? 2000 : 15_000
      const timer = setTimeout(() => {
        bufferReplyWaiters.delete(reqId)
        resolve(null)
      }, waitMs)
      bufferReplyWaiters.set(reqId, {
        wcId: wc.id,
        resolve: (info) => {
          clearTimeout(timer)
          resolve(info)
        },
      })
      wc.send(VERSIONS_CHANNELS.bufferRequest, reqId, purpose)
    })
  }

  // docx commit runs in the docs view (the proven path: live buffer,
  // materialize, dedup) — the shell asks and waits for its outcome
  const docxCommitWaiters = new Map<
    string,
    { wcId: number; resolve: (res: { ok: boolean; error?: string }) => void }
  >()
  ipcMain.on(VERSIONS_CHANNELS.commitDocxReply, (event, reqId: unknown, res: unknown) => {
    if (typeof reqId !== 'string') return
    if (event.senderFrame !== event.sender.mainFrame) return
    const waiter = docxCommitWaiters.get(reqId)
    if (!waiter || waiter.wcId !== event.sender.id) return
    docxCommitWaiters.delete(reqId)
    const r = res as { ok?: unknown; error?: unknown } | null
    waiter.resolve({
      ok: r?.ok === true,
      ...(r && typeof r.error === 'string' ? { error: r.error } : {}),
    })
  })
  const requestDocxCommit = (
    path: string,
    message: string,
  ): Promise<{ ok: boolean; error?: string } | null> => {
    const wcId = viewWcIdForPath(path)
    const wc = wcId !== null ? webContents.fromId(wcId) : null
    if (!wc || wc.isDestroyed()) return Promise.resolve(null)
    const reqId = randomUUID()
    return new Promise((resolve) => {
      const timer = setTimeout(() => {
        docxCommitWaiters.delete(reqId)
        resolve(null)
      }, 15_000)
      docxCommitWaiters.set(reqId, {
        wcId: wc.id,
        resolve: (res) => {
          clearTimeout(timer)
          resolve(res)
        },
      })
      wc.send(VERSIONS_CHANNELS.commitDocx, reqId, path, message)
    })
  }

  // docx restore loads into the editor and acknowledges: the panel must not
  // report success while the docs view failed to load the version
  const restoreDocxWaiters = new Map<
    string,
    { wcId: number; resolve: (res: { ok: boolean; error?: string }) => void }
  >()
  ipcMain.on(VERSIONS_CHANNELS.restoreDocxReply, (event, reqId: unknown, res: unknown) => {
    if (typeof reqId !== 'string') return
    if (event.senderFrame !== event.sender.mainFrame) return
    const waiter = restoreDocxWaiters.get(reqId)
    if (!waiter || waiter.wcId !== event.sender.id) return
    restoreDocxWaiters.delete(reqId)
    const r = res as { ok?: unknown; error?: unknown } | null
    waiter.resolve({
      ok: r?.ok === true,
      ...(r && typeof r.error === 'string' ? { error: r.error } : {}),
    })
  })
  const requestDocxRestore = (
    path: string,
    oid: string,
  ): Promise<{ ok: boolean; error?: string }> => {
    const wcId = viewWcIdForPath(path)
    const wc = wcId !== null ? webContents.fromId(wcId) : null
    if (!wc || wc.isDestroyed())
      return Promise.resolve({ ok: false, error: 'document view unavailable' })
    const reqId = randomUUID()
    return new Promise((resolve) => {
      const timer = setTimeout(() => {
        restoreDocxWaiters.delete(reqId)
        resolve({ ok: false, error: 'restore timed out' })
      }, 30_000)
      restoreDocxWaiters.set(reqId, {
        wcId: wc.id,
        resolve: (res) => {
          clearTimeout(timer)
          resolve(res)
        },
      })
      wc.send(VERSIONS_CHANNELS.restoreDocx, reqId, path, oid)
    })
  }

  ipcMain.handle(VERSIONS_CHANNELS.status, async (event, path: unknown) => {
    if (!isChromeSender(event.sender.id)) return { ok: false, error: 'forbidden' }
    if (typeof path !== 'string' || !isTabPath(path)) return { ok: false, error: 'forbidden' }
    const userDataDir = app.getPath('userData')
    try {
      if (!existsSync(path)) return { ok: false, error: 'file not found' }
      const result = await versionStatus({ userDataDir, docPath: path })
      // no head yet: there is nothing to differ against — a fresh document
      // must read clean, not "disk differs from last commit"
      if (!result.headOid) return { ok: true, ...result, changed: false }
      let added: number | undefined
      let removed: number | undefined
      if (result.changed && result.headOid) {
        try {
          const st = await stat(path, { bigint: true })
          const cachedStats = statusStatsCache.get(path)
          if (
            cachedStats &&
            cachedStats.headOid === result.headOid &&
            cachedStats.mtimeNs === st.mtimeNs &&
            cachedStats.size === st.size
          ) {
            added = cachedStats.added
            removed = cachedStats.removed
          } else {
            const format = formatFromPath(path)
            const cached = diskTextCache.get(path)
            const fresh =
              cached !== undefined && cached.mtimeNs === st.mtimeNs && cached.size === st.size
            let diskText: string | null
            if (fresh) {
              diskText = cached.text
            } else {
              const diskBytes = await readFile(path)
              diskText = await extractText(diskBytes, format)
              diskTextCache.set(path, { mtimeNs: st.mtimeNs, size: st.size, text: diskText })
              while (diskTextCache.size > DISK_TEXT_CACHE_MAX) {
                const oldest = diskTextCache.keys().next().value
                if (oldest === undefined) break
                diskTextCache.delete(oldest)
              }
            }
            const textA = await headTextFor(userDataDir, path, result.headOid, format)
            if (diskText !== null && textA !== null) {
              const diff = diffTexts(textA, diskText, { ignoreTrailingNumbers: true })
              added = diff.addedCount
              removed = diff.removedCount
            }
            statusStatsCache.set(path, {
              headOid: result.headOid,
              mtimeNs: st.mtimeNs,
              size: st.size,
              ...(added !== undefined ? { added } : {}),
              ...(removed !== undefined ? { removed } : {}),
            })
          }
        } catch {
          /* stats are best-effort: the dirty flag alone still drives the UI */
        }
      }
      return {
        ok: true,
        ...result,
        ...(added !== undefined ? { added } : {}),
        ...(removed !== undefined ? { removed } : {}),
      }
    } catch (err) {
      return { ok: false, error: String(err) }
    }
  })

  ipcMain.handle(VERSIONS_CHANNELS.commit, async (event, path: unknown, message: unknown) => {
    if (!isChromeSender(event.sender.id)) return { ok: false, error: 'forbidden' }
    if (typeof path !== 'string' || !isTabPath(path)) return { ok: false, error: 'forbidden' }
    if (typeof message !== 'string' || message.length > 512) {
      return { ok: false, error: 'invalid message' }
    }
    const userDataDir = app.getPath('userData')
    const trimmedMessage = message.trim()
    // safety net: a stuck repository operation (lock queue, slow git) must
    // never leave the panel's Commit spinner spinning forever — after 20s
    // the invoke answers with a timeout and the user can retry (user report:
    // commits hanging for minutes)
    const work = (async (): Promise<VersionsCommitResult> => {
      // a fresh profile may not have the repository yet (this is the first
      // commit of a never-saved-through-an-app document): ensure it so the
      // manual commit path works identically for every file type
      await ensureRepo({ userDataDir, docPath: path })
      const format = formatFromPath(path)
      if (format === 'docx') {
        // docx commits through the docs view (live buffer, materialize, dedup
        // — the proven path). A skipped buffer commit (buffer == HEAD) falls
        // through to the disk bytes, which may carry an external edit; other
        // errors are real and must not be masked by committing a stale file.
        const docxRes = await requestDocxCommit(path, trimmedMessage)
        if (docxRes?.ok) return docxRes
        const skippedBuffer = docxRes?.error === 'nothing to commit in the buffer'
        if (docxRes && !skippedBuffer && docxRes.error !== undefined) {
          return { ok: false, error: docxRes.error }
        }
        // a live docs view that did not answer (timeout) must not be masked by
        // committing stale disk bytes
        if (docxRes === null && viewWcIdForPath(path) !== null) {
          return { ok: false, error: 'document view did not respond' }
        }
        if (!existsSync(path)) return { ok: false, error: 'file not found' }
        const bytes = new Uint8Array(await readFile(path))
        const res = await commitVersion({
          userDataDir,
          docPath: path,
          bytes,
          // the panel's Commit button, not a save hook: blue "Commit" in the
          // timeline instead of the green "Save" of a persisted version
          source: 'commit',
          ...(trimmedMessage ? { message: trimmedMessage } : {}),
        })
        return res.ok ? { ok: true } : { ok: false, error: res.error }
      }
      // A shell-initiated commit of an app whose live buffer can only be
      // persisted by its own save pipeline (sheets/pdf): queue the message
      // before asking the bridge to flush, so the save's fire-and-forget
      // commitVersion picks up the user's message instead of a generic one.
      if (trimmedMessage) queueVersionCommitMessage(path, trimmedMessage)
      try {
        const viewWc = viewWcIdForPath(path)
        const live = await requestLiveBuffer(path, 'commit')
        if (live?.error) return { ok: false, error: live.error }
        // a live editor that timed out must not silently fall back to stale
        // disk bytes (only a sleeping/closed tab legitimately has no view)
        if (live === null && viewWc !== null) {
          return { ok: false, error: 'editor did not respond' }
        }
        let bytes: Uint8Array
        if (live?.bytes && live.dirty && live.bytes.byteLength > 0) {
          // unsaved live buffer: commit exactly what the user sees
          bytes = live.bytes
        } else {
          // clean buffer: the disk is the live state (and carries any external
          // edit or the flush-save sheets/pdf just performed). A still-dirty app
          // with no bytes means the flush failed — committing the stale disk
          // would silently drop the user's edits.
          if (live?.dirty) return { ok: false, error: 'live buffer could not be serialized' }
          if (!existsSync(path)) return { ok: false, error: 'file not found' }
          bytes = new Uint8Array(await readFile(path))
        }
        const res = await commitVersion({
          userDataDir,
          docPath: path,
          bytes,
          source: 'commit',
          ...(trimmedMessage ? { message: trimmedMessage } : {}),
        })
        return res.ok ? { ok: true } : { ok: false, error: res.error }
      } finally {
        clearQueuedVersionCommitMessage(path)
      }
    })()
    return await Promise.race([
      work,
      new Promise<VersionsCommitResult>((resolve) => {
        const timer = setTimeout(() => resolve({ ok: false, error: 'commit timed out' }), 20_000)
        work.then(
          () => clearTimeout(timer),
          () => clearTimeout(timer),
        )
      }),
    ])
  })

  ipcMain.handle(VERSIONS_CHANNELS.restore, async (event, path: unknown, oid: unknown) => {
    if (!isChromeSender(event.sender.id)) return { ok: false, error: 'forbidden' }
    if (typeof path !== 'string' || !isTabPath(path)) return { ok: false, error: 'forbidden' }
    if (typeof oid !== 'string') return { ok: false, error: 'invalid oid' }
    const userDataDir = app.getPath('userData')
    // only a commit from THIS document's history may be restored (the blob
    // reader walks any commit in the shared repository)
    if (!(await versionExistsInHistory({ userDataDir, docPath: path, oid }))) {
      return { ok: false, error: 'version not in this document history' }
    }
    const bytes = await readVersion({ userDataDir, docPath: path, oid })
    if (!bytes) return { ok: false, error: 'version unreadable' }
    // docx keeps its proven restore semantics: the version's bytes load into
    // the editor, the disk file is untouched until the next save (lazy-media
    // adoption resolves placeholders from the on-disk parts, so a disk
    // replace here would destroy them). The docs view does the load and acks.
    if (formatFromPath(path) === 'docx') {
      return await requestDocxRestore(path, oid)
    }
    // Close the owning tab BEFORE writing the version back. A sheets workbook
    // on its quick-create temp-backing path lives inside
    // <temp>/genoffice-imports/<uuid>; closing the tab tears the session down
    // and that cleanup deletes the whole import directory. Writing first and
    // closing after made the cleanup delete the just-restored file (user
    // screenshot: restore ENOENT / file gone). The close is prompt-free: the
    // panel's inline confirm already warned about unsaved changes.
    const owningTab = tabManager?.findTabByPath(path)
    if (owningTab) tabManager?.closeTabWithoutPrompt(owningTab.id)
    if (
      owningTab?.kind === 'sheets' &&
      path.toLowerCase().startsWith(join(app.getPath('temp'), 'genoffice-imports').toLowerCase())
    ) {
      // let the session teardown remove the import directory before the new
      // bytes land (bounded: a non-temp path simply keeps existing)
      const deadline = Date.now() + 2000
      while (Date.now() < deadline && existsSync(path)) {
        await new Promise((resolve) => setTimeout(resolve, 50))
      }
    }
    // atomic disk replace, then reload the owning tab on the new bytes: an
    // editor holding the old buffer must not autosave it over the restore.
    // A temp sibling can fail even when the target itself is writable: the
    // parent directory may be gone (a cleaned import/temp folder, an external
    // move) or the suffixed name too long for the path. Recreate the parent
    // and fall back to an in-place overwrite instead of failing with ENOENT
    // (user screenshot: restore on a new-blank workbook).
    const parent = dirname(path)
    const tmp = `${path}.genoffice-restore-${randomUUID()}`
    let wroteTmp = false
    let tmpError: unknown = null
    try {
      await mkdir(parent, { recursive: true })
      await writeFile(tmp, bytes)
      wroteTmp = true
    } catch (err) {
      tmpError = err
    }
    let renamed = false
    if (wroteTmp) {
      for (let attempt = 0; attempt < 5 && !renamed; attempt++) {
        try {
          await rename(tmp, path)
          renamed = true
        } catch {
          // Windows can refuse the rename while a handle still holds the
          // target (AV scan, a lingering view): back off and retry
          await new Promise((resolve) => setTimeout(resolve, 400 * (attempt + 1)))
        }
      }
    }
    if (!renamed) {
      // last resort: overwrite in place — atomicity is a nicety, restoring
      // the version is not (user reports: EPERM on rename, ENOENT on temp)
      try {
        await mkdir(parent, { recursive: true })
        await writeFile(path, bytes)
        renamed = true
      } catch (err) {
        rmSync(tmp, { force: true })
        // the tab was closed before the write: bring it back when the old
        // file is still there so a failed restore never eats the document
        if (owningTab && existsSync(path)) openDocumentPath(path)
        const detail = tmpError ? ` (temp copy: ${String(tmpError)})` : ''
        return { ok: false, error: `${String(err)}${detail}` }
      }
    }
    rmSync(tmp, { force: true })
    if (owningTab) openDocumentPath(path)
    return { ok: true }
  })

  // Delete one version from a document's history (2026-12-25 design): a real
  // deletion — deleteVersion rebuilds the surviving chain atomically (BH-D
  // pattern) and the gc reclaims the bytes. Base is protected inside the
  // package. The disk document is untouched, so no tab reload is needed; the
  // panel refreshes its list and the HEAD-move poll repaints other surfaces.
  ipcMain.handle(VERSIONS_CHANNELS.delete, async (event, path: unknown, oid: unknown) => {
    if (!isChromeSender(event.sender.id)) return { ok: false, error: 'forbidden' }
    if (typeof path !== 'string' || !isTabPath(path)) return { ok: false, error: 'forbidden' }
    if (typeof oid !== 'string') return { ok: false, error: 'invalid oid' }
    const res = await deleteVersion({ userDataDir: app.getPath('userData'), docPath: path, oid })
    if (!res.ok) {
      return { ok: false, reason: res.reason, error: res.reason ?? 'delete failed' }
    }
    return { ok: true, newHeadOid: res.newHeadOid }
  })

  // Export the document's full version history to a zip (design 2026-12-25):
  // the user flow gets the native save dialog with the remembered folder;
  // tests pass an explicit path to skip the dialog. One export at a time.
  let exportingVersions = false
  ipcMain.handle(VERSIONS_CHANNELS.export, async (event, path: unknown, zipPath: unknown) => {
    if (!isChromeSender(event.sender.id)) return { ok: false, error: 'forbidden' }
    if (typeof path !== 'string' || !isTabPath(path)) return { ok: false, error: 'forbidden' }
    if (exportingVersions) return { ok: false, error: 'export already running' }
    exportingVersions = true
    try {
      let target = typeof zipPath === 'string' ? zipPath : ''
      if (!target) {
        const win = BrowserWindow.fromWebContents(event.sender) ?? shellWindow
        const day = new Date().toISOString().slice(0, 10)
        const base = basename(path).replace(/\.[^.]+$/, '')
        const picked = await showSaveDialogWithMemory(dialog, win, {
          defaultPath: join(dirname(path), `${base}-history-${day}.zip`),
          filters: [{ name: 'ZIP', extensions: ['zip'] }],
        })
        if (!picked || picked.canceled || !picked.filePath) return { ok: false, canceled: true }
        target = picked.filePath
      }
      const res = await exportHistory({
        userDataDir: app.getPath('userData'),
        docPath: path,
        zipPath: target,
      })
      return res.ok
        ? { ok: true, versions: res.versions }
        : { ok: false, error: res.error ?? 'export failed' }
    } finally {
      exportingVersions = false
    }
  })

  // ── external-git sync of the mirror repository (design 2026-12-25, round 5) ──
  // Session credential cache — memory only, never persisted. Auth prompts go
  // to the chrome renderer (inline row in the versions panel) and wait up to
  // 60s for the answer; a cancel surfaces as a transport error.
  const gitCredentialCache = new Map<string, { username: string; password: string }>()
  const gitAuthWaiters = new Map<
    string,
    (creds: { username: string; password: string } | null) => void
  >()
  let gitAuthSeq = 0

  ipcMain.handle(VERSIONS_CHANNELS.gitInfo, async (event, path: unknown) => {
    const empty = { repoRoot: null, remotes: [] as string[], mirrorBranches: [] as string[] }
    if (!isChromeSender(event.sender.id)) return empty
    if (typeof path !== 'string' || !isTabPath(path)) return empty
    const repoRoot = findExternalGitRepo(path)
    if (!repoRoot) return empty
    const [remotes, mirrorBranches] = await Promise.all([
      listExternalRemotes(repoRoot),
      listMirrorBranches(repoRoot),
    ])
    return { repoRoot, remotes, mirrorBranches }
  })

  ipcMain.handle(VERSIONS_CHANNELS.gitSync, async (event, path: unknown) => {
    if (!isChromeSender(event.sender.id)) return { ok: false, error: 'forbidden' }
    if (typeof path !== 'string' || !isTabPath(path)) return { ok: false, error: 'forbidden' }
    const repoRoot = findExternalGitRepo(path)
    if (!repoRoot) return { ok: false, error: 'no-remote' }
    const remotes = await listExternalRemotes(repoRoot)
    if (remotes.length === 0) return { ok: false, error: 'no-remote' }
    // HTTPS-only transport (isomorphic-git http client): origin first, then
    // any https remote; SSH remotes are skipped, never half-supported
    const ordered = remotes.includes('origin')
      ? ['origin', ...remotes.filter((r) => r !== 'origin')]
      : remotes
    let remote = ''
    let remoteUrl = ''
    for (const name of ordered) {
      const url = (await getRemoteUrlFor(repoRoot, name)) ?? ''
      if (/^https?:\/\//i.test(url)) {
        remote = name
        remoteUrl = url
        break
      }
    }
    if (!remote) return { ok: false, error: 'no-https-remote' }
    const onAuth = async (): Promise<{ username: string; password: string } | null> => {
      const cached = gitCredentialCache.get(remoteUrl)
      if (cached) return cached
      const reqId = `gitauth-${++gitAuthSeq}`
      const creds = await new Promise<{ username: string; password: string } | null>((resolve) => {
        const timer = setTimeout(() => {
          gitAuthWaiters.delete(reqId)
          resolve(null)
        }, 60_000)
        gitAuthWaiters.set(reqId, (answer) => {
          clearTimeout(timer)
          resolve(answer)
        })
        shellWindow?.webContents.send(VERSIONS_CHANNELS.gitAuthRequest, {
          reqId,
          url: remoteUrl,
        })
      })
      if (!creds) return null
      gitCredentialCache.set(remoteUrl, creds)
      return creds
    }
    const res = await syncMirrorBranches({ repoRoot, remote, onAuth })
    return {
      ok: res.ok,
      pushed: res.pushed,
      pulled: res.pulled,
      diverged: res.diverged,
      error: res.error,
    }
  })

  ipcMain.handle(VERSIONS_CHANNELS.gitOpen, async (event, path: unknown) => {
    if (!isChromeSender(event.sender.id)) return false
    if (typeof path !== 'string' || !isTabPath(path)) return false
    const repoRoot = findExternalGitRepo(path)
    if (!repoRoot) return false
    return (await shell.openPath(repoRoot)) === ''
  })

  ipcMain.handle(VERSIONS_CHANNELS.gitCopyPath, async (event, path: unknown) => {
    if (!isChromeSender(event.sender.id)) return false
    if (typeof path !== 'string' || !isTabPath(path)) return false
    const repoRoot = findExternalGitRepo(path)
    if (!repoRoot) return false
    clipboard.writeText(repoRoot)
    return true
  })

  ipcMain.on(VERSIONS_CHANNELS.gitAuthReply, (_event, reqId: unknown, creds: unknown) => {
    if (typeof reqId !== 'string') return
    const resolve = gitAuthWaiters.get(reqId)
    if (!resolve) return
    gitAuthWaiters.delete(reqId)
    let parsed: { username: string; password: string } | null = null
    if (creds && typeof creds === 'object') {
      const c = creds as { username?: unknown; password?: unknown }
      if (typeof c.username === 'string' && typeof c.password === 'string') {
        parsed = { username: c.username, password: c.password }
      }
    }
    resolve(parsed)
  })

  ipcMain.handle(VERSIONS_CHANNELS.mirrorGet, (event) =>
    isChromeSender(event.sender.id) ? isExternalMirrorEnabled(app.getPath('userData')) : false,
  )
  ipcMain.handle(VERSIONS_CHANNELS.mirrorSet, (event, enabled: unknown) => {
    if (!isChromeSender(event.sender.id)) return
    setExternalMirrorEnabled(app.getPath('userData'), enabled === true)
  })

  // CHANGES section feed: the live editor buffer's dirty flag and its line
  // stats against HEAD (docs/md/html answer the bridge; other apps fall back
  // to the disk-vs-HEAD status poll in the panel)
  ipcMain.handle(VERSIONS_CHANNELS.bufferStats, async (event, path: unknown) => {
    if (!isChromeSender(event.sender.id)) return null
    if (typeof path !== 'string' || !isTabPath(path)) return null
    const live = await requestLiveBuffer(path, 'stats')
    // docx: the bridge's serialization context is unreliable in some flows,
    // so the close guard's dirty query (the proven source) backs it up
    const isDocx = formatFromPath(path) === 'docx'
    const docxDirty = async (): Promise<boolean | null> => {
      if (!isDocx) return null
      const wcId = viewWcIdForPath(path)
      const wc = wcId !== null ? webContents.fromId(wcId) : null
      if (!wc || wc.isDestroyed()) return null
      try {
        const state = await docsQueryCloseState(wc)
        // a busy/wedged renderer answers nothing (the close query fails closed):
        // the statistics poll treats that as unknown, not as dirty — a clean
        // document must not show "Unsaved changes in editor" (F29)
        return state.unresponsive === true ? null : state.dirty
      } catch {
        return null
      }
    }
    if (!live) {
      const guard = await docxDirty()
      return guard === null ? null : { dirty: guard }
    }
    // editor-unsaved only: disk-vs-HEAD dirtiness is `status.changed`, which
    // the panel reads separately. Mixing them mislabeled a saved-but-uncommitted
    // disk change as "editor dirty" and made the panel open the wrong diff mode.
    const dirty = live.dirty || (await docxDirty()) === true
    try {
      // the owning app computed buffer-vs-HEAD with its own extractor (docs:
      // same docxToText as HEAD, cached head text) — use it directly
      if (live.stats) {
        return {
          dirty,
          ...(live.stats.added !== undefined ? { added: live.stats.added } : {}),
          ...(live.stats.removed !== undefined ? { removed: live.stats.removed } : {}),
          ...(live.stats.equal !== undefined ? { equal: live.stats.equal } : {}),
        }
      }
      // the live text: the bridge's cheap text when it has it, else the
      // extraction of its bytes — never a serialization the app cannot do
      const format = formatFromPath(path)
      let liveText: string | null = live.text ?? null
      if (liveText === null && live.bytes) {
        liveText = await extractText(live.bytes, format)
      }
      if (liveText === null) return { dirty }
      const userDataDir = app.getPath('userData')
      const st = await versionStatus({ userDataDir, docPath: path })
      // Before the first commit there is no HEAD to compare against — the
      // baseline is the empty document, so stats and diffs work immediately
      // on a brand-new document instead of only after commit #1.
      const headOid = st.headOid ?? ''
      const cached = bufferStatsCache.get(path)
      if (cached && cached.headOid === headOid && cached.liveText === liveText) {
        return {
          dirty,
          added: cached.added,
          removed: cached.removed,
          equal: cached.equal,
        }
      }
      const textHead = st.headOid ? await headTextFor(userDataDir, path, st.headOid, format) : ''
      if (textHead === null) return { dirty }
      const diff = diffTexts(textHead, liveText, { ignoreTrailingNumbers: true })
      // equal needs the raw text to match too: the normalized comparison hides
      // a trailing-number-only edit, and the panel must not call the buffer
      // clean when it differs from HEAD (docx does the same via contentChanged;
      // audit 2026-12-26: md/html/sheets lost that edit and could not Commit)
      const equal = diff.equal && textHead === liveText
      bufferStatsCache.set(path, {
        headOid,
        liveText,
        added: diff.addedCount,
        removed: diff.removedCount,
        equal,
      })
      return {
        dirty,
        added: diff.addedCount,
        removed: diff.removedCount,
        equal,
      }
    } catch {
      return { dirty }
    }
  })

  // CHANGES section diff: HEAD against the live buffer (bridge) or the disk
  // file — the +N/−N line opens it, exactly like the docs pane's buffer diff
  ipcMain.handle(VERSIONS_CHANNELS.diffHead, async (event, path: unknown, mode: unknown) => {
    if (!isChromeSender(event.sender.id)) return null
    if (typeof path !== 'string' || !isTabPath(path)) return null
    if (mode !== 'buffer' && mode !== 'disk') return null
    try {
      const userDataDir = app.getPath('userData')
      const st = await versionStatus({ userDataDir, docPath: path })
      const format = formatFromPath(path)
      // no HEAD yet (brand-new document): diff against the empty baseline
      let textHead: string | null = ''
      let headBytes: Uint8Array = new Uint8Array(0)
      if (st.headOid) {
        textHead = await headTextFor(userDataDir, path, st.headOid, format)
        if (textHead === null) return null
        const hb = await readVersion({ userDataDir, docPath: path, oid: st.headOid })
        if (!hb) return null
        headBytes = hb
      }
      let textOther: string | null = null
      let otherBytes: Uint8Array | null = null
      if (mode === 'buffer') {
        const live = await requestLiveBuffer(path, 'diff')
        // no answer (view gone, bridge timeout, read failure): the disk is not
        // what the panel counted on — unsaved work outranks the disk (P10), so
        // answer nothing instead of a disk-vs-HEAD diff the caller did not ask
        // for (the modal shows "unavailable"). Only an app that answered
        // without bytes/text (pdf pending edits) falls back to the saved
        // working-tree difference below.
        if (live === null || live.error) return null
        // serialized bytes first (docs serializes the buffer and extracts
        // with the SAME docxToText as HEAD); the app's cheap live text is
        // the fallback for text-only bridges
        if (live.bytes) {
          otherBytes = live.bytes
          textOther = await extractText(live.bytes, format)
        }
        if (textOther === null && live?.text != null) textOther = live.text
        if (textOther === null && existsSync(path)) {
          otherBytes = new Uint8Array(await readFile(path))
          textOther = await extractText(otherBytes, format)
        }
        if (textOther === null) return null
      } else {
        if (!existsSync(path)) return null
        otherBytes = new Uint8Array(await readFile(path))
        textOther = await extractText(otherBytes, format)
      }
      if (textHead === null || textOther === null) return null
      return {
        ...diffTexts(textHead, textOther, { ignoreTrailingNumbers: true }),
        ...(otherBytes ? { contentChanged: !documentsHaveSameContent(headBytes, otherBytes) } : {}),
      }
    } catch {
      return null
    }
  })

  // commit broadcast: an open drawer repaints the moment any app commits
  onVersionsCommitted(({ docPath, headOid }) => {
    if (shellWindow && !shellWindow.isDestroyed()) {
      shellWindow.webContents.send(VERSIONS_CHANNELS.changed, { path: docPath, headOid })
    }
  })
  // "+" new-file menu — native for the same reason as the tab list above
  ipcMain.handle(TABS_CHANNELS.showNewMenu, (_event, x: unknown, y: unknown) => {
    if (!tabManager || !shellWindow) return
    const menu = Menu.buildFromTemplate([
      // enabled:false so pre-Sonoma macOS / Windows (no 'header' support) degrade
      // to an inert label instead of a clickable no-op item
      { label: tm('menuSectionNew'), type: 'header', enabled: false },
      {
        label: tm('menuNewDoc'),
        icon: menuIcons().docx,
        click: () => newDocTab(),
      },
      {
        label: tm('menuNewSheet'),
        icon: menuIcons().xlsx,
        click: () => void newSheetTab(),
      },
      {
        label: tm('menuNewSlide'),
        icon: menuIcons().pptx,
        click: () => newSlideTab(),
      },
      {
        label: tm('menuNewMarkdown'),
        icon: menuIcons().md,
        click: () => newMarkdownTab(),
      },
      {
        label: tm('menuNewHtml'),
        icon: menuIcons().html,
        click: () => newHtmlTab(),
      },
      {
        label: WHITEBOARD_NAME,
        icon: menuIcons().whiteboard,
        click: () => newWhiteboardTab(),
      },
      {
        label: tm('menuNewPdf'),
        icon: menuIcons().pdf,
        click: () => void newPdfTab(),
      },
      { type: 'separator' },
      { label: tm('menuOpen'), click: () => void openFileViaDialog() },
    ])
    menu.popup({
      window: shellWindow,
      ...(typeof x === 'number' && typeof y === 'number'
        ? { x: Math.round(x), y: Math.round(y) }
        : {}),
    })
  })
}

// ---- home menu ----

async function openFileViaDialog(): Promise<void> {
  const win = shellWindow ?? BrowserWindow.getFocusedWindow()
  if (!win) return
  const result = await showOpenDialogWithMemory(dialog, win, {
    filters: [{ name: tm('filterSupported'), extensions: OPEN_DIALOG_EXTENSIONS }],
    properties: ['openFile', 'multiSelections'],
  })
  if (!result.canceled) for (const path of result.filePaths) openDocumentPath(path)
}

function buildHomeMenu(whiteboard = false): void {
  const labels = appMenuLabels(currentLang())
  // macOS only: the application menu is spelled out so it can carry a
  // Settings entry of our own (role:'appMenu' is a fixed template)
  const appMenu = appMenuTemplate(process.platform, labels, {
    appLabel: app.name,
    extra: [settingsMenuItem(labels)],
  })
  const template: MenuItemConstructorOptions[] = [
    ...(appMenu ? [appMenu] : []),
    {
      label: tm('menuFile'),
      submenu: [
        { label: tm('menuSectionNew'), type: 'header', enabled: false },
        {
          label: tm('menuNewDoc'),
          accelerator: 'CmdOrCtrl+N',
          click: () => newDocTab(),
        },
        {
          label: tm('menuNewSheet'),
          click: () => void newSheetTab(),
        },
        { label: tm('menuNewSlide'), click: () => newSlideTab() },
        { label: tm('menuNewMarkdown'), click: () => newMarkdownTab() },
        { label: tm('menuNewHtml'), click: () => newHtmlTab() },
        { label: WHITEBOARD_NAME, click: () => newWhiteboardTab() },
        { label: tm('menuNewPdf'), click: () => void newPdfTab() },
        { type: 'separator' },
        {
          label: tm('menuOpen'),
          accelerator: 'CmdOrCtrl+O',
          click: () => void openFileViaDialog(),
        },
        { type: 'separator' },
        ...(whiteboard
          ? [
              {
                label: tm('menuSave'),
                accelerator: 'CmdOrCtrl+S',
                click: () => {
                  const target = activeEditorTarget('whiteboard', () =>
                    tabManager?.activeWhiteboardTab(),
                  )
                  if (target) requestWhiteboardSave(target.webContents)
                },
              },
              {
                label: tm('menuSaveAs'),
                accelerator: 'CmdOrCtrl+Shift+S',
                click: () => {
                  const target = activeEditorTarget('whiteboard', () =>
                    tabManager?.activeWhiteboardTab(),
                  )
                  if (target) requestWhiteboardSave(target.webContents, true)
                },
              },
            ]
          : []),
        whiteboard
          ? {
              label: tm('menuClose'),
              accelerator: 'CmdOrCtrl+W',
              click: () => closeFocusedEditor(),
            }
          : { role: 'close', label: tm('menuClose') },
        { type: 'separator' },
        settingsMenuItem(labels),
      ],
    },
    viewMenuTemplate(),
    editMenuTemplate(process.platform, appMenuLabels(currentLang())),
    windowMenuTemplate(process.platform, appMenuLabels(currentLang())),
    {
      role: 'help',
      label: tm('menuHelp'),
      submenu: [
        { label: tm('menuUserGuide'), accelerator: 'F1', click: () => tabManager?.openHelpTab() },
        { type: 'separator' },
        { label: tm('thirdPartyNotices'), click: () => void openThirdPartyNotices() },
        { type: 'separator' },
        checkUpdatesMenuItem(appMenuLabels(currentLang())),
        aboutMenuItem(appMenuLabels(currentLang())),
      ],
    },
  ]
  Menu.setApplicationMenu(Menu.buildFromTemplate(template))
}

// ---- pdf menu (pdf-main has no menu of its own; the shell owns pdf tabs, so it builds one) ----

function buildPdfMenu(): void {
  const labels = appMenuLabels(currentLang())
  // macOS only: the application menu is spelled out so it can carry a
  // Settings entry of our own (role:'appMenu' is a fixed template)
  const appMenu = appMenuTemplate(process.platform, labels, {
    appLabel: app.name,
    extra: [settingsMenuItem(labels)],
  })
  const template: MenuItemConstructorOptions[] = [
    ...(appMenu ? [appMenu] : []),
    {
      label: tm('menuFile'),
      submenu: [
        {
          label: tm('menuOpen'),
          accelerator: 'CmdOrCtrl+O',
          click: () => void openFileViaDialog(),
        },
        { type: 'separator' },
        {
          label: tm('backToHome'),
          accelerator: 'Shift+CmdOrCtrl+H',
          click: () => tabManager?.openHomeTab(),
        },
        { type: 'separator' },
        {
          label: tm('menuSave'),
          accelerator: 'CmdOrCtrl+S',
          click: () => {
            const tab = activePdfTarget()
            if (tab) void flushPdfSave(tab.webContents)
          },
        },
        {
          label: tm('menuSaveAs'),
          accelerator: 'CmdOrCtrl+Shift+S',
          click: () => void savePdfAs(),
        },
        { type: 'separator' },
        // local pdf2docx (P4): in-process PDFium wasm, no cloud counterpart
        {
          label: tm('menuExportDocx'),
          click: () => void exportPdfAsDocxLocal(),
        },
        // local pdf2pptx (P25): one slide per page, no cloud counterpart
        {
          label: tm('menuExportPptx'),
          click: () => void exportPdfAsPptxLocal(),
        },
        // local pdf2xlsx (P26): one worksheet per page, no cloud counterpart
        {
          label: tm('menuExportXlsx'),
          click: () => void exportPdfAsXlsxLocal(),
        },
        { type: 'separator' },
        {
          label: tm('menuPrint'),
          accelerator: 'CmdOrCtrl+P',
          click: () => {
            const tab = activePdfTarget()
            if (tab) sendPdfPrintRequest(tab.webContents)
          },
        },
        { type: 'separator' },
        {
          label: tm('menuClose'),
          accelerator: 'CmdOrCtrl+W',
          click: () => closeFocusedEditor(),
        },
        { type: 'separator' },
        settingsMenuItem(labels),
      ],
    },
    editMenuTemplate(process.platform, appMenuLabels(currentLang())),
    windowMenuTemplate(process.platform, appMenuLabels(currentLang())),
    {
      role: 'help',
      label: tm('menuHelp'),
      submenu: [
        { label: tm('thirdPartyNotices'), click: () => void openThirdPartyNotices() },
        { type: 'separator' },
        checkUpdatesMenuItem(appMenuLabels(currentLang())),
        aboutMenuItem(appMenuLabels(currentLang())),
      ],
    },
  ]
  Menu.setApplicationMenu(Menu.buildFromTemplate(template))
}

// ---- markdown menu (markdown-main has no menu of its own; the shell owns markdown tabs) ----

function buildMarkdownMenu(): void {
  const labels = appMenuLabels(currentLang())
  // macOS only: the application menu is spelled out so it can carry a
  // Settings entry of our own (role:'appMenu' is a fixed template)
  const appMenu = appMenuTemplate(process.platform, labels, {
    appLabel: app.name,
    extra: [settingsMenuItem(labels)],
  })
  const template: MenuItemConstructorOptions[] = [
    ...(appMenu ? [appMenu] : []),
    {
      label: tm('menuFile'),
      submenu: [
        {
          label: tm('menuOpen'),
          accelerator: 'CmdOrCtrl+O',
          click: () => void openFileViaDialog(),
        },
        { type: 'separator' },
        {
          label: tm('backToHome'),
          accelerator: 'Shift+CmdOrCtrl+H',
          click: () => tabManager?.openHomeTab(),
        },
        { type: 'separator' },
        {
          label: tm('menuSave'),
          accelerator: 'CmdOrCtrl+S',
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) void requestMarkdownSave(tab.webContents, 'save')
          },
        },
        {
          label: tm('menuSaveAs'),
          accelerator: 'CmdOrCtrl+Shift+S',
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) void requestMarkdownSave(tab.webContents, 'saveAs')
          },
        },
        {
          label: labels.nameWithAi,
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) sendMarkdownNameWithAiRequest(tab.webContents)
          },
        },
        { type: 'separator' },
        {
          label: tm('menuExportDocx'),
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) sendMarkdownExportRequest(tab.webContents, 'docx')
          },
        },
        {
          label: tm('menuExportPdf'),
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) sendMarkdownExportRequest(tab.webContents, 'pdf')
          },
        },
        {
          label: tm('menuExportImages'),
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) sendMarkdownExportRequest(tab.webContents, 'png')
          },
        },
        {
          label: tm('menuOpenInDocs'),
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) sendMarkdownExportRequest(tab.webContents, 'docs')
          },
        },
        { type: 'separator' },
        {
          label: tm('menuPrint'),
          accelerator: 'CmdOrCtrl+P',
          click: () => {
            const tab = activeMarkdownTarget()
            if (tab) sendMarkdownPrintRequest(tab.webContents)
          },
        },
        { type: 'separator' },
        {
          label: tm('menuClose'),
          accelerator: 'CmdOrCtrl+W',
          click: () => closeFocusedEditor(),
        },
        { type: 'separator' },
        settingsMenuItem(labels),
      ],
    },
    editMenuTemplate(process.platform, appMenuLabels(currentLang())),
    windowMenuTemplate(process.platform, appMenuLabels(currentLang())),
    {
      role: 'help',
      label: tm('menuHelp'),
      submenu: [
        { label: tm('thirdPartyNotices'), click: () => void openThirdPartyNotices() },
        { type: 'separator' },
        checkUpdatesMenuItem(appMenuLabels(currentLang())),
        aboutMenuItem(appMenuLabels(currentLang())),
      ],
    },
  ]
  Menu.setApplicationMenu(Menu.buildFromTemplate(template))
}

// ---- html menu (html-main has no menu of its own; the shell owns html tabs) ----

function buildHtmlMenu(): void {
  const labels = appMenuLabels(currentLang())
  // macOS only: the application menu is spelled out so it can carry a
  // Settings entry of our own (role:'appMenu' is a fixed template)
  const appMenu = appMenuTemplate(process.platform, labels, {
    appLabel: app.name,
    extra: [settingsMenuItem(labels)],
  })
  const template: MenuItemConstructorOptions[] = [
    ...(appMenu ? [appMenu] : []),
    {
      label: tm('menuFile'),
      submenu: [
        {
          label: tm('menuOpen'),
          accelerator: 'CmdOrCtrl+O',
          click: () => void openFileViaDialog(),
        },
        { type: 'separator' },
        {
          label: tm('backToHome'),
          accelerator: 'Shift+CmdOrCtrl+H',
          click: () => tabManager?.openHomeTab(),
        },
        { type: 'separator' },
        {
          label: tm('menuSave'),
          accelerator: 'CmdOrCtrl+S',
          click: () => {
            const tab = activeHtmlTarget()
            if (tab) void requestHtmlSave(tab.webContents, 'save')
          },
        },
        {
          label: tm('menuSaveAs'),
          accelerator: 'CmdOrCtrl+Shift+S',
          click: () => {
            const tab = activeHtmlTarget()
            if (tab) void requestHtmlSave(tab.webContents, 'saveAs')
          },
        },
        {
          label: labels.nameWithAi,
          click: () => {
            const tab = activeHtmlTarget()
            if (tab) sendHtmlNameWithAiRequest(tab.webContents)
          },
        },
        { type: 'separator' },
        {
          label: tm('menuExportDocx'),
          click: () => {
            const tab = activeHtmlTarget()
            if (tab) sendHtmlExportRequest(tab.webContents, 'docx')
          },
        },
        {
          label: tm('menuExportPdf'),
          click: () => {
            const tab = activeHtmlTarget()
            if (tab) sendHtmlExportRequest(tab.webContents, 'pdf')
          },
        },
        {
          label: tm('menuExportHtml'),
          click: () => {
            const tab = activeHtmlTarget()
            if (tab) sendHtmlExportRequest(tab.webContents, 'html')
          },
        },
        { type: 'separator' },
        {
          label: tm('menuPrint'),
          accelerator: 'CmdOrCtrl+P',
          click: () => {
            const tab = activeHtmlTarget()
            if (tab) sendHtmlPrintRequest(tab.webContents)
          },
        },
        { type: 'separator' },
        {
          label: tm('menuClose'),
          accelerator: 'CmdOrCtrl+W',
          click: () => closeFocusedEditor(),
        },
        { type: 'separator' },
        settingsMenuItem(labels),
      ],
    },
    editMenuTemplate(process.platform, appMenuLabels(currentLang())),
    windowMenuTemplate(process.platform, appMenuLabels(currentLang())),
    {
      role: 'help',
      label: tm('menuHelp'),
      submenu: [
        { label: tm('thirdPartyNotices'), click: () => void openThirdPartyNotices() },
        { type: 'separator' },
        checkUpdatesMenuItem(appMenuLabels(currentLang())),
        aboutMenuItem(appMenuLabels(currentLang())),
      ],
    },
  ]
  Menu.setApplicationMenu(Menu.buildFromTemplate(template))
}

/**
 * Save As for pdf tabs: write pending edits to the picked path only, then open the copy.
 * Non-destructive: the original file is never written, and a cancelled dialog changes
 * nothing on disk (dialog first, no flush into the source).
 */
/** In-flight guard (same pattern as exportPdfAsDocxLocal): a re-trigger while the dialog
    or write is active must not start a second flow that overwrites the first one's
    waiter/target grant or clears its autosave pause early */
let savingPdfAs = false

async function savePdfAs(tab = activePdfTarget()): Promise<void> {
  const host = pdfHostWindow(tab)
  if (!tab?.filePath || !host || savingPdfAs) return
  savingPdfAs = true
  // Pause renderer autosave for the whole flow: the dialog blurs the window, and a
  // blur-triggered autosave would write the pending edits into the original file
  setPdfSaveAsInFlight(tab.webContents, true)
  try {
    const picked = await showSaveDialogWithMemory(dialog, host, {
      defaultPath: tab.filePath,
      filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
    })
    const target = pdfSaveAsTarget(picked, tab.filePath)
    if (!target) return
    if (pdfIsDirty(tab.webContents.id) || pdfCarriesOldVersions(tab.filePath)) {
      // Renderer applies its pending edits onto the source bytes; the pdf main
      // process writes the result to the picked path only, without the versions
      // that earlier saves replaced
      if (!(await requestPdfSaveAs(tab.webContents, target))) return
    } else {
      // No pending edits → a byte-identical copy
      await atomicCopyFile(tab.filePath, target)
    }
    openDocumentPath(target)
  } catch (err) {
    console.error('[shell] pdf save as failed:', err)
    showErrorDialog(host, tm('errPdfSaveAsFailed'), err)
  } finally {
    savingPdfAs = false
    setPdfSaveAsInFlight(tab.webContents, false)
  }
}

/**
 * In-flight guard: covers the whole flow (dialogs included) so re-triggering
 * from the menu can never start a second conversion
 */
let exportingPdfDocx = false

/**
 * Export as Word for pdf tabs, fully local (pdf2docx P4): flush pending
 * edits, pick the destination, convert in-process via PDFium wasm, write the
 * file and open it in a Docs tab. No login, no credits.
 */
async function exportPdfAsDocxLocal(format: 'docx' | 'md' | 'html' = 'docx'): Promise<void> {
  const tab = activePdfTarget()
  const host = pdfHostWindow(tab)
  if (!tab?.filePath || !host) return
  if (exportingPdfDocx) {
    void dialog.showMessageBox(host, {
      type: 'info',
      message: tm('pdfDocxBusyMsg'),
    })
    return
  }
  exportingPdfDocx = true
  try {
    if (!(await flushPdfSave(tab.webContents, true))) return
    const picked = await showSaveDialogWithMemory(dialog, host, {
      defaultPath: tab.filePath.replace(/\.pdf$/i, `.${format}`),
      filters: [
        format === 'docx'
          ? { name: tm('filterWord'), extensions: ['docx'] }
          : format === 'md'
            ? { name: 'Markdown', extensions: ['md'] }
            : { name: tm('filterHtml'), extensions: ['html'] },
      ],
    })
    if (picked.canceled || !picked.filePath) return
    // If the destination is already open in a docs tab, close it first (its
    // normal unsaved-changes guard applies) so the converted file opens fresh
    // instead of leaving a stale tab whose next save would clobber the result.
    const findStaleTab = () =>
      format === 'docx'
        ? tabManager?.findDocsTabByPath(picked.filePath)
        : format === 'md'
          ? tabManager?.findMarkdownTabByPath(picked.filePath)
          : tabManager?.findHtmlTabByPath(picked.filePath)
    const staleTabId = findStaleTab()
    if (staleTabId) {
      await tabManager?.closeTab(staleTabId)
      tabManager?.activateTab(tab.id)
      if (findStaleTab()) return
    }
    host.setProgressBar(2)
    // encrypted PDFs prompt for the password (P23), looping on wrong entries;
    // null result = user cancelled the prompt → abort silently
    const pdfPath = tab.filePath
    const result = await convertPdfFileToDocxLocalWithPrompt(
      pdfPath,
      (retry) =>
        promptPdfPassword(host, {
          fileName: basename(pdfPath),
          retry,
          busy: false,
          lang: currentLang(),
          strings: {
            title: tm('pdfPwdTitle'),
            prompt: tm('pdfPwdPrompt'),
            retryPrompt: tm('pdfPwdRetryPrompt'),
            ok: tm('pdfPwdOk'),
            cancel: tm('btnCancel'),
            verifying: tm('pdfPwdVerifying'),
            label: tm('pdfPwdLabel'),
            placeholder: tm('pdfPwdPlaceholder'),
            show: tm('pdfPwdShow'),
            hide: tm('pdfPwdHide'),
          },
        }),
      (page, total) => {
        if (host && !host.isDestroyed() && total > 0) {
          host.setProgressBar(page / total)
        }
      },
    )
    if (result === null) return
    if (format === 'docx') await atomicWriteFile(picked.filePath, result.docx)
    else await exportDocxBytesHeadless(result.docx, picked.filePath, format, basename(pdfPath))

    // degrade transparency (plan §7.6 dual-track split): whole scan → say so
    // once; individual image-fallback pages → name them;
    // OCR-recovered scans ('ocr') are SUCCESSES — announce the recovery (the
    // user should proofread machine-read text), never the image-export notice
    const ocrPages = result.pageResults.filter((r) => r.status === 'ocr').map((r) => r.page)
    const imagePages = result.pageResults
      .filter((r) => r.status !== 'ok' && r.status !== 'ocr')
      .map((r) => r.page)
    // Markdown cannot carry the image fallback, so for it those pages are
    // missing rather than "exported as images"; HTML keeps them like Word
    const imagesLost = format === 'md'
    // scannedDocument means "mostly scanned"; for Markdown only a document
    // where every page is an unrecognized scan is really empty (degraded
    // pages had text, so even a fully degraded file is reported page by page)
    const nothingLeft = imagesLost
      ? result.pageResults.every((r) => r.status === 'scanned')
      : result.scannedDocument
    if (nothingLeft) {
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm(imagesLost ? 'pdfMdLocalMissingMsg' : 'pdfDocxLocalScannedMsg'),
        detail: tm(imagesLost ? 'pdfMdLocalScannedDetail' : 'pdfDocxLocalScannedDetail'),
      })
    } else if (imagePages.length > 0 && ocrPages.length > 0) {
      // mixed documents surface BOTH facts in one dialog: which pages shipped
      // as images and which carry machine-read text the user should proofread
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm(imagesLost ? 'pdfMdLocalMissingMsg' : 'pdfDocxLocalDegradedMsg'),
        detail:
          tm(imagesLost ? 'pdfMdLocalDroppedDetail' : 'pdfDocxLocalDegradedDetail', {
            pages: imagePages.join(', '),
          }) +
          '\n\n' +
          tm('pdfDocxLocalOcrDetail', { pages: ocrPages.join(', ') }),
      })
    } else if (imagePages.length > 0) {
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm(imagesLost ? 'pdfMdLocalMissingMsg' : 'pdfDocxLocalDegradedMsg'),
        detail: tm(imagesLost ? 'pdfMdLocalDroppedDetail' : 'pdfDocxLocalDegradedDetail', {
          pages: imagePages.join(', '),
        }),
      })
    } else if (ocrPages.length > 0) {
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm('pdfDocxLocalOcrMsg'),
        detail: tm('pdfDocxLocalOcrDetail', { pages: ocrPages.join(', ') }),
      })
    }
    openDocumentPath(picked.filePath)
  } catch (err) {
    if (host && !host.isDestroyed()) {
      // structured load failures (P22): password-protected / damaged PDFs get
      // a human-readable explanation instead of the raw PDFium error string
      const detail =
        err instanceof PdfLoadError
          ? err.code === 'password-required'
            ? tm('pdfDocxLocalEncryptedDetail')
            : err.code === 'unsupported'
              ? // certificate-based or otherwise unsupported security (FPDF
                // error 5): a hard PDFium boundary — no password can open it
                // locally, so the message must NOT suggest one (P24 C)
                tm('pdfDocxLocalUnsupportedEncDetail')
              : tm('pdfDocxLocalCorruptDetail')
          : err instanceof Error
            ? err.message
            : String(err)
      void dialog.showMessageBox(host, {
        type: 'error',
        message: tm(format === 'docx' ? 'pdfDocxFailedMsg' : 'pdfConvertFailedMsg'),
        detail,
      })
    }
  } finally {
    // the prompt window may still be open when the loop exits through cancel
    // or a non-password error thrown mid-retry
    closePdfPasswordDialog()
    exportingPdfDocx = false
    if (host && !host.isDestroyed()) host.setProgressBar(-1)
  }
}

/**
 * Markdown / HTML come out of the Word reconstruction: the in-memory .docx
 * is parked in a temp dir and the hidden Docs exporter serializes it.
 */
async function exportDocxBytesHeadless(
  docx: Uint8Array,
  outPath: string,
  format: 'md' | 'html',
  sourceName: string,
): Promise<void> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-pdf-convert-'))
  try {
    const docxPath = join(dir, sourceName.replace(/\.pdf$/i, '') + '.docx')
    await atomicWriteFile(docxPath, docx)
    await exportDocsHeadless(docxPath, outPath, format)
  } finally {
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
}

/**
 * Export as PowerPoint for pdf tabs, fully local (pdf2pptx P25): flush
 * pending edits, pick the destination, convert in-process via PDFium wasm,
 * write the file and open it in a Slides tab. No login, no credits. Shares
 * the in-flight guard with the Word exports so pdfium never runs two
 * conversions at once.
 */
async function exportPdfAsPptxLocal(): Promise<void> {
  const tab = activePdfTarget()
  const host = pdfHostWindow(tab)
  if (!tab?.filePath || !host) return
  if (exportingPdfDocx) {
    void dialog.showMessageBox(host, {
      type: 'info',
      message: tm('pdfPptxBusyMsg'),
    })
    return
  }
  exportingPdfDocx = true
  try {
    if (!(await flushPdfSave(tab.webContents, true))) return
    const picked = await showSaveDialogWithMemory(dialog, host, {
      defaultPath: tab.filePath.replace(/\.pdf$/i, '.pptx'),
      filters: [{ name: tm('filterPpt'), extensions: ['pptx'] }],
    })
    if (picked.canceled || !picked.filePath) return
    // same stale-tab handling as the Word export (see exportPdfAsDocxLocal),
    // against the slides tab that may already show the destination file
    const staleTabId = tabManager?.findSlidesTabByPath(picked.filePath)
    if (staleTabId) {
      await tabManager?.closeTab(staleTabId)
      tabManager?.activateTab(tab.id)
      if (tabManager?.findSlidesTabByPath(picked.filePath)) return
    }
    host.setProgressBar(2)
    // encrypted PDFs prompt for the password (P23), looping on wrong entries;
    // null result = user cancelled the prompt → abort silently
    const pdfPath = tab.filePath
    const result = await convertPdfFileToPptxLocalWithPrompt(
      pdfPath,
      (retry) =>
        promptPdfPassword(host, {
          fileName: basename(pdfPath),
          retry,
          busy: false,
          lang: currentLang(),
          strings: {
            title: tm('pdfPwdTitle'),
            prompt: tm('pdfPwdPrompt'),
            retryPrompt: tm('pdfPwdRetryPrompt'),
            ok: tm('pdfPwdOk'),
            cancel: tm('btnCancel'),
            verifying: tm('pdfPwdVerifying'),
            label: tm('pdfPwdLabel'),
            placeholder: tm('pdfPwdPlaceholder'),
            show: tm('pdfPwdShow'),
            hide: tm('pdfPwdHide'),
          },
        }),
      (page, total) => {
        if (host && !host.isDestroyed() && total > 0) {
          host.setProgressBar(page / total)
        }
      },
    )
    if (result === null) return
    await atomicWriteFile(picked.filePath, result.pptx)

    // degrade transparency (same split as the Word export): whole scan vs
    // individual image-fallback pages
    const imagePages = result.pageResults.filter((r) => r.status !== 'ok').map((r) => r.page)
    if (result.scannedDocument) {
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm('pdfDocxLocalScannedMsg'),
        detail: tm('pdfPptxLocalScannedDetail'),
      })
    } else if (imagePages.length > 0) {
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm('pdfDocxLocalDegradedMsg'),
        detail: tm('pdfDocxLocalDegradedDetail', { pages: imagePages.join(', ') }),
      })
    }
    openDocumentPath(picked.filePath)
  } catch (err) {
    if (host && !host.isDestroyed()) {
      // structured load failures (P22): same explanations as the Word export
      const detail =
        err instanceof PdfLoadError
          ? err.code === 'password-required'
            ? tm('pdfDocxLocalEncryptedDetail')
            : err.code === 'unsupported'
              ? tm('pdfDocxLocalUnsupportedEncDetail')
              : tm('pdfDocxLocalCorruptDetail')
          : err instanceof Error
            ? err.message
            : String(err)
      void dialog.showMessageBox(host, {
        type: 'error',
        message: tm('pdfPptxFailedMsg'),
        detail,
      })
    }
  } finally {
    closePdfPasswordDialog()
    exportingPdfDocx = false
    if (host && !host.isDestroyed()) host.setProgressBar(-1)
  }
}

/**
 * Export as Excel for pdf tabs, fully local (pdf2xlsx P26): flush pending
 * edits, pick the destination, convert in-process via PDFium wasm, write the
 * file and open it in a Sheets tab. No login, no credits. Shares the
 * in-flight guard with the Word/PowerPoint exports so pdfium never runs two
 * conversions at once.
 */
async function exportPdfAsXlsxLocal(): Promise<void> {
  const tab = activePdfTarget()
  const host = pdfHostWindow(tab)
  if (!tab?.filePath || !host) return
  if (exportingPdfDocx) {
    void dialog.showMessageBox(host, {
      type: 'info',
      message: tm('pdfXlsxBusyMsg'),
    })
    return
  }
  exportingPdfDocx = true
  try {
    if (!(await flushPdfSave(tab.webContents, true))) return
    const picked = await showSaveDialogWithMemory(dialog, host, {
      defaultPath: tab.filePath.replace(/\.pdf$/i, '.xlsx'),
      filters: [{ name: tm('filterExcel'), extensions: ['xlsx'] }],
    })
    if (picked.canceled || !picked.filePath) return
    // same stale-tab handling as the Word export (see exportPdfAsDocxLocal),
    // against the sheets tab that may already show the destination file
    const staleTabId = tabManager?.findSheetsTabByPath(picked.filePath)
    if (staleTabId) {
      await tabManager?.closeTab(staleTabId)
      tabManager?.activateTab(tab.id)
      if (tabManager?.findSheetsTabByPath(picked.filePath)) return
    }
    host.setProgressBar(2)
    // encrypted PDFs prompt for the password (P23), looping on wrong entries;
    // null result = user cancelled the prompt → abort silently
    const pdfPath = tab.filePath
    const result = await convertPdfFileToXlsxLocalWithPrompt(
      pdfPath,
      (retry) =>
        promptPdfPassword(host, {
          fileName: basename(pdfPath),
          retry,
          busy: false,
          lang: currentLang(),
          strings: {
            title: tm('pdfPwdTitle'),
            prompt: tm('pdfPwdPrompt'),
            retryPrompt: tm('pdfPwdRetryPrompt'),
            ok: tm('pdfPwdOk'),
            cancel: tm('btnCancel'),
            verifying: tm('pdfPwdVerifying'),
            label: tm('pdfPwdLabel'),
            placeholder: tm('pdfPwdPlaceholder'),
            show: tm('pdfPwdShow'),
            hide: tm('pdfPwdHide'),
          },
        }),
      (page, total) => {
        if (host && !host.isDestroyed() && total > 0) {
          host.setProgressBar(page / total)
        }
      },
    )
    if (result === null) return
    await atomicWriteFile(picked.filePath, result.xlsx)

    // degrade transparency: pages that could not become cells got a notice
    // row on their worksheet instead of an image (a spreadsheet has none)
    const noticePages = result.pageResults.filter((r) => r.status !== 'ok').map((r) => r.page)
    if (result.scannedDocument) {
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm('pdfDocxLocalScannedMsg'),
        detail: tm('pdfXlsxLocalScannedDetail'),
      })
    } else if (noticePages.length > 0) {
      await dialog.showMessageBox(host, {
        type: 'info',
        message: tm('pdfXlsxLocalSkippedMsg'),
        detail: tm('pdfXlsxLocalSkippedDetail', { pages: noticePages.join(', ') }),
      })
    }
    openDocumentPath(picked.filePath)
  } catch (err) {
    if (host && !host.isDestroyed()) {
      // structured load failures (P22): same explanations as the Word export
      const detail =
        err instanceof PdfLoadError
          ? err.code === 'password-required'
            ? tm('pdfDocxLocalEncryptedDetail')
            : err.code === 'unsupported'
              ? tm('pdfDocxLocalUnsupportedEncDetail')
              : tm('pdfDocxLocalCorruptDetail')
          : err instanceof Error
            ? err.message
            : String(err)
      void dialog.showMessageBox(host, {
        type: 'error',
        message: tm('pdfXlsxFailedMsg'),
        detail,
      })
    }
  } finally {
    closePdfPasswordDialog()
    exportingPdfDocx = false
    if (host && !host.isDestroyed()) host.setProgressBar(-1)
  }
}

// The pdf renderer's converter dropdown funnels into the same local conversion
// flows as the File menu items (dialogs, password prompt, in-flight guard included)
ipcMain.handle(PDF_CHANNELS.convertOffice, async (e, format: unknown) => {
  // only the active pdf tab may trigger a conversion (its file is the source)
  if (activePdfTarget()?.webContents.id !== e.sender.id) return
  if (format === 'docx' || format === 'md' || format === 'html') await exportPdfAsDocxLocal(format)
  else if (format === 'xlsx') await exportPdfAsXlsxLocal()
  else if (format === 'pptx') await exportPdfAsPptxLocal()
})

function openThirdPartyNotices(): Promise<string> {
  const path = app.isPackaged
    ? join(process.resourcesPath, 'THIRD-PARTY-NOTICES.txt')
    : join(app.getAppPath(), 'build', 'THIRD-PARTY-NOTICES.txt')
  return shell.openPath(path)
}

/** every module's File menu gets a way back to the launcher */
function installBackToHomeItems(): void {
  const backToHomeItem: MenuItemConstructorOptions = {
    label: tm('backToHome'),
    accelerator: 'Shift+CmdOrCtrl+H',
    click: () => tabManager?.openHomeTab(),
  }
  // on the Mac ⇧⌘H is Replace, as in Word, Excel and PowerPoint
  const inEditor =
    process.platform === 'darwin' ? { ...backToHomeItem, accelerator: undefined } : backToHomeItem
  setDocsExtraFileMenuItems([inEditor])
  setDocsMenuDecorator(() => {
    withUserGuide()
    withViewMenu()
  })
  setSheetsExtraFileMenuItems([inEditor])
  setSlidesExtraFileMenuItems([inEditor])
}

/** The Settings view lives in the Home tab, so every app's menu points here:
 *  ⌘, lands on it from anywhere in the suite. The window comes back first if
 *  it was hidden or minimized, and asking again re-opens the same panel —
 *  the renderer keeps one. */
function openSettingsView(): void {
  const win = shellWindow ?? BrowserWindow.getFocusedWindow()
  if (!win || win.isDestroyed()) return
  if (win.isMinimized()) win.restore()
  win.show()
  win.focus()
  tabManager?.openHomeTab()
  win.webContents.send(HOME_CHANNELS.openSettings, { section: 'general' })
}

function installDockMenu(): void {
  if (process.platform !== 'darwin') return
  app.dock?.setMenu(
    Menu.buildFromTemplate([
      { label: tm('menuHome'), click: () => tabManager?.openHomeTab() },
      {
        label: tm('menuNewDoc'),
        click: () => newDocTab(),
      },
      {
        label: tm('menuNewSheet'),
        click: () => void newSheetTab(),
      },
      { label: tm('menuNewSlide'), click: () => newSlideTab() },
      { label: tm('menuNewMarkdown'), click: () => newMarkdownTab() },
      { label: tm('menuNewPdf'), click: () => void newPdfTab() },
    ]),
  )
}

// On mainland-China networks the main process's Node fetch (undici) bypasses the system proxy,
// so direct calls to overseas LLM/image-search APIs time out or get region-blocked (403).
// Prefer proxy env vars (terminal launch); a packaged app launched from Finder inherits no shell
// env vars, so fall back to the system HTTP proxy. The renderer uses Chromium's system proxy and
// is unaffected. Same bootstrap as slides-main startSlidesStandalone.
// awaited by login IPC so the first status probe / login click cannot race the proxy resolution
let proxyBootstrap: Promise<void> = Promise.resolve()

async function installMainProcessProxy(): Promise<void> {
  let proxyUrl = [
    process.env.HTTPS_PROXY,
    process.env.https_proxy,
    process.env.HTTP_PROXY,
    process.env.http_proxy,
    process.env.ALL_PROXY,
    process.env.all_proxy,
  ].find((v) => v && /^https?:\/\//.test(v))
  if (!proxyUrl) {
    try {
      // PAC/rule proxies answer per-host: probe the host the login flow, the
      // Genspark LLM proxy and the gsk CLI actually target
      const resolved = await session.defaultSession.resolveProxy('https://www.genspark.ai/')
      const m = /PROXY\s+([^;\s]+)/.exec(resolved)
      if (m) proxyUrl = `http://${m[1]}`
    } catch {
      /* no system proxy */
    }
  }
  if (!proxyUrl) return
  // spawned gsk CLI children (login/search/…) do their own fetch and never see
  // the dispatcher below — forward the proxy to them via env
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

// ---- lifecycle (the shell is the only owner) ----

let pendingLaunchPaths = collectLaunchPaths(process.argv)
let controlServer: ControlServer | null = null

// show() does not un-minimize, and on macOS ⌘W destroys the shell window while the
// app keeps running — either way a file opened from Finder would land out of sight.
function revealShellWindow(): void {
  if (!shellWindow) createShellWindow()
  if (shellWindow?.isMinimized()) shellWindow.restore()
  shellWindow?.show()
  shellWindow?.focus()
}

function openLaunchPaths(paths: readonly string[]): void {
  let opened = false
  for (const filePath of paths) opened = openDocumentPath(filePath) || opened
  if (!opened) tabManager?.openHomeTab()
}

// On macOS a file opened from Finder is not in argv; it arrives via the open-file event (before ready).
// If another instance already holds the lock, this process exits, and the path must ride along in
// the lock request's additionalData to the surviving instance — so the lock request is deferred
// until ready, after the path is known.
app.on('open-file', (event, filePath) => {
  event.preventDefault()
  if (!app.isReady()) {
    if (!pendingLaunchPaths.includes(filePath)) pendingLaunchPaths.push(filePath)
    return
  }
  revealShellWindow()
  openLaunchPaths([filePath])
})

app.on('second-instance', (_event, argv, _cwd, additionalData) => {
  const paths = collectLaunchPaths(argv, additionalData)
  revealShellWindow()
  openLaunchPaths(paths)
})

installNavigationGuard(app)
installContextMenu(app, () => contextMenuLabels(currentLang()))
registerAiIpc()
const openHomeSettings = (section: 'aiModel' | 'skills'): void => {
  const win = shellWindow
  if (!win || win.isDestroyed()) return
  // the request may come from a detached window or while the shell is minimized
  if (win.isMinimized()) win.restore()
  win.show()
  win.focus()
  tabManager?.openHomeTab()
  win.webContents.send(HOME_CHANNELS.openSettings, { section })
}
ipcMain.handle('ai:open-model-settings', () => openHomeSettings('aiModel'))
ipcMain.handle('ai:open-skills-settings', () => openHomeSettings('skills'))
// Model file naming. Registered here beside the other AI wiring so every
// window type can reach it.
registerAiNamingIpc(() => currentLang())
registerProjectIpc()
registerDocsIpc()
registerHomeIpc()
registerIntegrationsIpc({
  settingsPath: APP_SETTINGS_PATH,
  window: () => shellWindow,
  cliDir: app.isPackaged
    ? join(process.resourcesPath, 'cli')
    : join(APPS_ROOT, '..', 'packages', 'cli', 'bin'),
  skillPath: app.isPackaged
    ? join(process.resourcesPath, 'cli', 'skills', 'genoffice', 'SKILL.md')
    : join(APPS_ROOT, '..', 'skills', 'genoffice', 'SKILL.md'),
  cliPackageJson: app.isPackaged
    ? join(process.resourcesPath, 'cli', 'package.json')
    : join(APPS_ROOT, '..', 'packages', 'cli', 'package.json'),
  recommendedSkillsDir: app.isPackaged
    ? join(process.resourcesPath, 'cli', 'skills', 'recommended')
    : join(APPS_ROOT, '..', 'skills', 'recommended'),
})
registerTabsIpc()
registerDroppedFilesIpc()
registerUserSkillsIpc({
  cliRunner: makeUserCliRunner,
  folderRoots: folderRootPaths,
  senderFile: (wcId) =>
    tabManager?.describeWebContents(wcId)?.filePath ?? detachedFileForWebContents(wcId),
})

// sheets' project:resolveChat goes through the handler registered by docs-main; the sessionId reverse lookup hooks in here
setSessionPathResolver(resolveSheetsSessionPath)

/** Dev-only pid marker for the takeover below; scoped to userData like the lock itself. */
const devPidFile = () => join(app.getPath('userData'), 'dev-instance.pid')

/** Hidden-window exporters, one per editor module (HEADLESS_TARGETS says which formats each takes). */
const headlessExporters: HeadlessExporters = {
  docs: exportDocsHeadless,
  sheets: (input, outPath) => exportSheetsPdfHeadless(input, outPath),
  slides: (input, outPath) => exportSlidesPdfHeadless(input, outPath),
  markdown: (input, outPath) => exportMarkdownPdfHeadless(input, outPath),
  html: exportHtmlHeadless,
}

/**
 * The whole `--headless-export` run: no shell window, no menus, no updater,
 * no single-instance lock (a GUI instance may well be running). Prints
 * exactly one line and exits with the genoffice convention (0/1/2/3).
 */
async function runHeadlessExportEntry(
  parsed: Exclude<HeadlessArgvParse, { kind: 'none' }>,
): Promise<void> {
  const outcome =
    parsed.kind === 'error'
      ? ({ ok: false, code: HEADLESS_EXIT.badArgs, message: parsed.message } as const)
      : await runHeadlessExport(parsed.request, headlessExporters)
  const json = parsed.kind === 'error' ? parsed.json : parsed.request.json
  stopSheetsSidecar()
  for (const win of BrowserWindow.getAllWindows()) if (!win.isDestroyed()) win.destroy()
  // Writing to a pipe can finish asynchronously, and app.exit() would cut the
  // envelope off mid-line; wait for the flush (but never longer than 2s).
  const line = formatHeadlessEnvelope(outcome, json) + '\n'
  await new Promise<void>((resolve) => {
    const bail = setTimeout(resolve, 2000)
    process.stdout.write(line, () => {
      clearTimeout(bail)
      resolve()
    })
  })
  // app.quit() always exits 0; the genoffice envelope needs the real code, and
  // every teardown this run owns has already happened.
  app.exit(headlessExitCode(outcome))
}

app.whenReady().then(async () => {
  configureWhiteboard({
    preloadPath: join(WHITEBOARD_OUT, 'preload', 'index.js'),
    rendererUrl: process.env.WHITEBOARD_RENDERER_URL,
    language: currentLang,
    theme: currentTheme,
    aiModelSettings: true,
    generatePicture: async (prompt, aspect) => {
      const made = await generateImageTool(join(app.getPath('userData'), 'ai-settings.json'), {
        prompt,
        aspectRatio: aspect,
      })
      const image = made.url ? await fetchRemoteImage(made.url) : null
      if (!image?.ok) throw new Error(made.error ?? 'The generated image could not be fetched.')
      return readBodyCapped(image, MAX_GENERATED_IMAGE_BYTES)
    },
    insertPicture: async (wc, target, picture) => {
      if (!boardInsertHost) throw new Error('GenOffice is not ready')
      await insertIntoLatestTab(boardInsertHost, target, picture)
      if (detachedWindowForWebContents(wc.id)) revealShellWindow()
    },
    defaultDir: defaultSaveDir,
    recoveryDir: () => join(app.getPath('userData'), 'whiteboard-autosave'),
    saved: (wc, path) => {
      tabManager?.setTabFileFor(wc.id, path)
      detachedSetFileFor(wc.id, path)
      recordRecentFile(path)
    },
  })
  registerWhiteboardIpc()
  // the editors take the ceiling before anything can be opened: the headless
  // export opens documents too
  setDelimitedImportLimit(currentCsvImportLimitMb() * 1024 * 1024)
  // first scan waits for the windows to come up; later ones follow folder changes
  setTimeout(() => ensureFileIndexer()?.refresh(), 4000)
  installRendererProtocol({
    docs: join(DOCS_OUT, 'renderer'),
    sheets: join(SHEETS_OUT, 'renderer'),
    slides: join(SLIDES_OUT, 'renderer'),
    pdf: join(PDF_OUT, 'renderer'),
    markdown: join(MARKDOWN_OUT, 'renderer'),
    html: join(HTML_OUT, 'renderer'),
    whiteboard: join(WHITEBOARD_OUT, 'renderer'),
    // the manual shares the shell's own renderer bundle (help mode)
    help: join(__dirname, '../renderer'),
  })
  if (headlessArgv.kind !== 'none') {
    // Headless renderers use the same shared language as editor tabs.
    currentLang()
    await runHeadlessExportEntry(headlessArgv)
    return
  }
  const lockData = () =>
    pendingLaunchPaths.length > 0
      ? { launchPath: pendingLaunchPaths[0], launchPaths: pendingLaunchPaths }
      : {}
  let hasLock = app.requestSingleInstanceLock(lockData())
  if (!hasLock && !app.isPackaged) {
    // Dev watch restart: electron-vite SIGTERMs the previous instance and spawns this
    // one immediately. Chromium turns that SIGTERM into a graceful quit (Node's
    // process.on('SIGTERM') never fires in the main process), and the quit can wedge
    // in the close-confirmation flow — the zombie then keeps the single-instance lock,
    // this instance quits, and electron-vite's on-close handler exits with it, killing
    // the renderer dev server (blank shell window until a manual dev restart).
    // The previous instance is doomed either way: kill it and take over the lock.
    try {
      const oldPid = Number(readFileSync(devPidFile(), 'utf-8').trim())
      if (Number.isFinite(oldPid) && oldPid > 0 && oldPid !== process.pid) {
        // pid-recycling guard: only kill if that pid is still an Electron process
        const cmd = execSync(`ps -o command= -p ${oldPid}`).toString()
        if (cmd.includes('Electron')) process.kill(oldPid, 'SIGKILL')
      }
    } catch {
      // no previous instance recorded / already gone (ps exits non-zero)
    }
    for (let i = 0; i < 20 && !hasLock; i++) {
      await new Promise((r) => setTimeout(r, 150))
      hasLock = app.requestSingleInstanceLock(lockData())
    }
  }
  if (!hasLock) {
    app.quit()
    return
  }
  // another GenOffice-family app re-logging in rotates the shared key; the
  // home page re-reads its account status. A logout that leaves only the
  // gsk CLI fallback key is not a login
  stopAuthWatch = watchGskApiKey(() => {
    if (!loadGenofficeAuth()) return
    for (const w of BrowserWindow.getAllWindows())
      w.webContents.send(HOME_CHANNELS.accountLoginEvent, { phase: 'success' })
  })
  // A browser-approved login is otherwise invisible from the app: the approval
  // happens in the system browser and nothing navigates back. Pull the window
  // the user left back to the front and tell every view, so the surface they
  // logged in from — an editor AI panel included — confirms the login at once.
  setGenofficeLoginSuccessListener(() => {
    if (shellWindow && !shellWindow.isDestroyed()) {
      if (shellWindow.isMinimized()) shellWindow.restore()
      shellWindow.show()
      shellWindow.moveTop()
      shellWindow.focus()
    }
    app.focus({ steal: true })
    for (const wc of webContents.getAllWebContents())
      if (!wc.isDestroyed()) wc.send('ai:gsk-login-landed')
  })
  // a registry left by a crashed instance must not block genoffice writes
  ownsOpenDocumentsRegistry = true
  publishOpenDocuments(OPEN_DOCUMENTS_PATH(), [])
  if (!app.isPackaged) {
    try {
      writeFileSync(devPidFile(), String(process.pid))
    } catch {
      // best-effort: without the marker the next restart just retries the lock
    }
  }

  proxyBootstrap = installMainProcessProxy()
  // Settle the shared uiLang from saved settings BEFORE any tab renderer can
  // ask 'app:get-language': the editor handlers return the i18n module's
  // mutable lang, whose 'zh' default otherwise wins the race for whichever
  // tab loads first (e.g. sheets booting in Chinese while docs shows English).
  currentLang()
  // native menus/dialogs/scrollbars follow the persisted theme from first paint
  nativeTheme.themeSource = currentTheme()
  // stamp the star-prompt install-age clock on the first launch carrying the feature,
  // and detect upgrade launches (version changed since the previous run)
  try {
    const settings = readAppSettings(APP_SETTINGS_PATH())
    const starState = readStarPrompt()
    const stamped = withFirstRun(starState, Date.now())
    if (stamped !== starState) writeStarPrompt(stamped)

    const prevVersion =
      typeof settings[LAST_RUN_VERSION_KEY] === 'string'
        ? (settings[LAST_RUN_VERSION_KEY] as string)
        : null
    const currentVersion = app.getVersion()
    upgradeStarPromptPending = isUpgradeLaunch(
      prevVersion,
      currentVersion,
      settings.onboardingSeen === true,
    )
    if (prevVersion !== currentVersion)
      writeAppSetting(APP_SETTINGS_PATH(), LAST_RUN_VERSION_KEY, currentVersion)
  } catch {
    // settings write failures must never block startup
  }
  // off the startup path: a symlink / registry write nobody is waiting for
  setTimeout(() => installCliLinkBestEffort(APP_SETTINGS_PATH()), 3000)
  initAnalytics()
  setGskAppId(
    resolveGskAppId(
      app.isPackaged,
      () => JSON.parse(readFileSync(join(app.getAppPath(), 'package.json'), 'utf8')),
      process.env,
    ),
  )
  analytics.track('app_launch')
  if (voiceControlEnabled()) analytics.track('voice_control_on')
  startSheetsCaptureServer()
  // Register the docs renderer bridge listeners before the MCP server can take
  // a visible-editing request.
  installDocsBridge()
  installSheetsBridge()
  // MCP server: localhost-only, docx generation for external agents. Deps are
  // injected so the mcp module never imports this file back.
  // family controls are referenced twice (their own tools + the open-documents
  // tool), so create them once here
  const mcpDocsControl = createDocsControl({
    openBlankTab: () => openBlankDocsTabForMcp(),
    authorizeSave: authorizeMcpDocWrite,
    abandonBlankTab: (wcId) => {
      if (tabManager) abandonBlankTabForMcp(tabManager.docsTabs(), wcId)
    },
  })
  const mcpSlidesControl = createSlidesControl({
    openBlankTab: () => openBlankSlidesTabForMcp(),
    abandonBlankTab: (wcId) => {
      if (tabManager) abandonBlankTabForMcp(tabManager.slidesTabs(), wcId)
    },
  })
  const insertTabs = (kind: 'docs' | 'slides') =>
    (kind === 'docs' ? tabManager?.docsTabs() : tabManager?.slidesTabs()) ?? []
  boardInsertHost = {
    latestTab: (kind) => tabManager?.latestLiveTab(kind)?.webContents.id,
    openBlankTab: (kind) =>
      kind === 'docs' ? mcpDocsControl.openBlankTab() : mcpSlidesControl.openBlankTab(),
    abandonBlankTab: (kind, wcId) => void abandonBlankTabForMcp(insertTabs(kind), wcId),
    insert: async (kind, wcId, picture) => {
      if (kind === 'slides') {
        const { base64, width, height } = picture
        return insertPictureInTab(wcId, { base64, width, height })
      }
      await mcpDocsControl.runCommand(wcId, 'insert_picture_at_selection', {
        dataUrl: picture.dataUrl,
      })
    },
    reveal: (kind, wcId) => {
      const tab = insertTabs(kind).find((t) => t.webContents.id === wcId)
      if (tab) tabManager?.activateTab(tab.id)
    },
  }
  const mcpSheetsControl = createSheetsControl({
    openBlankTab: () => openBlankSheetsTabForMcp(),
    authorizeSave: authorizeMcpSheetWrite,
    abandonBlankTab: (wcId) => abandonBlankSheetsTabForMcp(wcId),
  })
  const mcpWhiteboardControl = createWhiteboardControl()
  const mcpOpenTargets: OpenTargetDeps = {
    list: async () => {
      const tabs = tabManager ? await tabManager.openDocuments() : []
      return [...tabs, ...(await detachedOpenDocuments())]
    },
    webContentsFor: (tabId) =>
      tabManager?.webContentsForTab(tabId) ?? detachedWebContentsFor(tabId),
    // an agent editing a background tab would otherwise work where nobody can
    // see it: switch to that tab and bring its window forward first
    activate: (tabId) => {
      if (!activateDetached(tabId)) tabManager?.activateTab(tabId)
    },
    revealWindow: (tabId) => {
      if (!isDetachedTabId(tabId)) revealShellWindow()
    },
  }
  configureMcpRuntime({
    version: app.getVersion(),
    defaultSaveDir: () => defaultSaveDir(),
    openPath: (filePath) => routeDocumentPath(filePath),
    docsControl: mcpDocsControl,
    slidesControl: mcpSlidesControl,
    sheetsControl: mcpSheetsControl,
    // documents the user has open: the tab list plus each family's own bridge,
    // so an agent reaches a tab nobody but the user opened
    openDocumentsControl: createOpenDocumentsControl({
      list: async () => {
        const tabs = tabManager ? await tabManager.openDocuments() : []
        return [...tabs, ...(await detachedOpenDocuments())]
      },
      webContentsFor: (tabId) =>
        tabManager?.webContentsForTab(tabId) ?? detachedWebContentsFor(tabId),
      closeTab: (tabId) =>
        closeDetachedWithoutPrompt(tabId) || (tabManager?.closeTabWithoutPrompt(tabId) ?? false),
      defaultSaveDir: () => defaultSaveDir(),
      docs: mcpDocsControl,
      sheets: mcpSheetsControl,
      slides: mcpSlidesControl,
      slidesDiscard: discardSlidesRecovery,
      sheetsDiscard: discardSheetsRecovery,
      markdown: {
        read: markdownReadText,
        save: markdownSaveToPath,
        discard: markdownDiscardPendingAssets,
      },
      html: {
        read: htmlReadText,
        save: htmlSaveToPath,
        discard: htmlDiscardPendingAssets,
      },
      whiteboard: {
        read: async (contents) => boardReadout(await whiteboardPage(contents)),
        save: saveWhiteboardTo,
        discard: discardWhiteboardRecovery,
      },
    }),
    // the headless create_*/read_* tools delegate to the bundled genoffice CLI
    // (the same engines, no second implementation); it runs on the app's own
    // Node runtime via ELECTRON_RUN_AS_NODE
    cliRunner: bundledCliRunner(),
    // lets the content tools take a `document` argument (tab id or path) and edit
    // a tab the *user* has open, with no create_session involved
    resolveTarget: createOpenTargetResolver(mcpOpenTargets),
    whiteboardControl: mcpWhiteboardControl,
    resolveWhiteboardTarget: createWhiteboardTargetResolver(mcpOpenTargets),
    logFilePath: join(app.getPath('userData'), 'mcp-log.txt'),
  })
  void startMcpFromSettings(currentMcpSettings()).catch((error) => {
    console.error('[mcp] failed to start on boot:', error)
  })
  installGrantRelease()
  installUiScale()
  installTabKeys()
  createShellWindow()
  installVoiceControl({
    tools: buildInProcessTools,
    documents: async () => (tabManager ? await tabManager.openDocuments() : []),
    cli: {
      executable: process.execPath,
      entry: app.isPackaged
        ? join(process.resourcesPath, 'cli', 'genoffice.cjs')
        : join(APPS_ROOT, '..', 'packages', 'cli', 'dist', 'genoffice.cjs'),
    },
    parentWindow: () => shellWindow,
    tabContents: (id) => tabManager?.webContentsForTab(id),
    activeTab: () => {
      const tab = tabManager?.list().find((entry) => entry.active)
      return tab && tab.kind !== 'home' && tab.kind !== 'help' ? tab : null
    },
    showTab: (id) => tabManager?.activateTab(id),
    showHome: () => tabManager?.openHomeTab(),
    closeTabs: async (ids) => {
      if (tabManager) await closeTabsInOrder(tabManager, ids)
    },
    reopenClosed: () => recentlyClosed.reopenNext(openDocumentPath, existsSync),
    showWindow: () => {
      if (!shellWindow || shellWindow.isDestroyed()) return
      if (shellWindow.isMinimized()) shellWindow.restore()
      shellWindow.show()
      shellWindow.moveTop()
      app.focus({ steal: true })
    },
    newTab: (kind) =>
      ({
        pdf: newPdfTab,
        markdown: newMarkdownTab,
        html: newHtmlTab,
        whiteboard: newWhiteboardTab,
      })[kind](),
    enabled: voiceControlEnabled,
    setEnabled: (on) => {
      const turnedOn = on && !voiceControlEnabled()
      writeAppSetting(APP_SETTINGS_PATH(), 'voiceControlEnabled', on)
      if (turnedOn) analytics.track('voice_control_on')
    },
  })
  // deferred to ready: labels need currentLang(), which reads app.getLocale()
  installBackToHomeItems()
  installDockMenu()
  setUpdateCheckInvoker(() => void checkForUpdatesNow())
  // every app's Settings entry (⌘, / Ctrl+,) lands on the shell's Settings view
  setSettingsInvoker(() => openSettingsView())
  initAutoUpdater(
    () => shellWindow,
    currentUpdateChannel(),
    autoUpdateCheckEnabled,
    silentInstallUpdateEnabled,
    {
      read: () => {
        const saved = readAppSettings(APP_SETTINGS_PATH()).dismissedUpdate as
          { version?: unknown; at?: unknown } | undefined
        return typeof saved?.version === 'string' && typeof saved.at === 'number'
          ? { version: saved.version, at: saved.at }
          : null
      },
      write: (dismissedUpdate) => writeAppSettings(APP_SETTINGS_PATH(), { dismissedUpdate }),
    },
  )
  // resource watchdog: a renderer that stays hot for minutes gets diagnostics
  // recorded and the user an offer to close the document (headless exports
  // are short-lived and unattended)
  if (headlessArgv.kind === 'none') {
    startRendererWatchdog({
      describe: (wc) => tabManager?.describeWebContents(wc.id) ?? null,
      parentWindow: (wc) => BrowserWindow.fromWebContents(wc) ?? shellWindow,
      closeDocument: async (wc) => {
        const id = tabManager?.tabIdForWebContents(wc.id)
        if (id && tabManager) await tabManager.closeTab(id)
        else BrowserWindow.fromWebContents(wc)?.close()
      },
      t: (key, params) => tm(key, params),
    })
    // a document renderer that dies leaves a blank tab: say so, record what is
    // known, and offer to reopen the file or close the tab
    const taskLimitProbe = createTaskLimitProbe({
      platform: process.platform,
      readFile: (path) => readFileSync(path, 'utf8'),
      childPids: () =>
        app
          .getAppMetrics()
          .map((m) => m.pid)
          .filter((pid) => pid !== process.pid),
    })
    const taskLimit = (): ReturnType<typeof taskLimitProbe.check> => {
      const hit = taskLimitProbe.check()
      if (hit?.fresh)
        console.warn(
          `[shell] task limit reached: pids.max ${hit.limit}, pids.current ${hit.current}, ` +
            `${hit.refused} refused, in ${hit.cgroup}. The system refuses new threads and ` +
            'processes for the app until the limit is raised (cgroup pids.max / systemd TasksMax).',
        )
      return hit
    }
    // The refusal counters only tell anything against a recent reading: one taken
    // long ago would blame this loss for a refusal from any time since, of this
    // app or of a neighbour under the same limit.
    taskLimitProbe.sample()
    if (process.platform === 'linux')
      setInterval(() => taskLimitProbe.sample(), TASK_LIMIT_SAMPLE_MS).unref()
    app.on('child-process-gone', (_event, details) => {
      if (isUnexpectedGone(details.reason)) taskLimit()
    })
    app.on('render-process-gone', (_event, wc, details) => {
      void handleRendererGone(wc.id, details, {
        taskLimit,
        describe: (id) => tabManager?.describeWebContents(id) ?? describeDetachedWebContents(id),
        record: (name, data) =>
          writeFile(join(app.getPath('userData'), name), JSON.stringify(data, null, 2)),
        ask: async (options) => {
          const host = detachedWindowForWebContents(wc.id) ?? shellWindow
          const parent = host && !host.isDestroyed() ? host : null
          const box = { type: 'warning' as const, ...options }
          const { response } = parent
            ? await dialog.showMessageBox(parent, box)
            : await dialog.showMessageBox(box)
          return response
        },
        // the renderer is gone: there is nothing left to ask about unsaved changes
        closeTab: (id) => {
          const tabId = tabManager?.tabIdForWebContents(id)
          if (tabId) tabManager?.closeDeadTab(tabId)
          else closeDetachedForWebContents(id)
        },
        reopen: (filePath) => {
          openDocumentPath(filePath)
        },
        t: (key, params) => tm(key, params),
        metrics: () => ({
          app: app.getAppMetrics(),
          systemMemory: process.getSystemMemoryInfo(),
        }),
      })
    })
  }

  openWithLastSession(pendingLaunchPaths)
  pendingLaunchPaths = []
  for (const recoverAs of pendingUnsavedNewRecoveries()) void newSheetTab(recoverAs)

  startControlServer(
    app.getPath('userData'),
    controlHandler({
      reveal: revealShellWindow,
      openDocument: openDocumentPath,
      activateTab: (id) => {
        if (!activateDetached(id)) tabManager?.activateTab(id)
      },
      findTab: (path) => tabManager?.findTabByPath(path) ?? findDetachedTabByPath(path),
    }),
  ).then(
    (server) => {
      controlServer = server
    },
    (err: unknown) => console.warn('[control] not listening:', err),
  )

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length > 0) return
    createShellWindow()
    openWithLastSession([])
  })
})

/**
 * The last session's documents ahead of the launch paths. The restore is
 * armed while it runs and disarmed once the documents have finished loading
 * — or once a grace period has passed, whichever comes first (genoffice#2891, review
 * of genoffice#2905): one crashed launch no longer costs the whole list, but a
 * document that crashes the app at launch twice in a row still drops it —
 * the crash-loop guard. The writes straddle the open on purpose: a crash
 * between them is what the arm records. Excluded folders never reopen
 * (genoffice#2906).
 */
function openWithLastSession(launchPaths: readonly string[]): void {
  const settings = readAppSettings(APP_SETTINGS_PATH())
  const plan = consumeLastSessionPlan(settings, launchPaths)
  const excluded = readExcludedFolders(settings)
  const paths = plan.paths.filter((p) => !isUnderExcludedFolder(p, excluded))
  for (const write of plan.writes) {
    try {
      writeAppSettings(APP_SETTINGS_PATH(), write)
    } catch (err) {
      console.warn('[shell] could not update the session restore state:', err)
    }
  }
  if (plan.dropped)
    console.warn(
      '[shell] the session restore crashed twice in a row; the saved document list was dropped',
    )
  const knownTabs = new Set((tabManager?.list() ?? []).map((tab) => tab.id))
  openLaunchPaths(paths)
  disarmOnceRestoredLoaded(plan, knownTabs)
}

// the pending disarm of the launch restore; flushed on a clean close so a quit
// inside the grace period does not count as a crashed restore attempt
let pendingRestoreRelease: RestoreRelease | null = null

/**
 * Disarm the restore only once the restored documents have actually finished
 * loading — or once the app has survived the grace period, whichever comes
 * first (review of genoffice#2905). `openLaunchPaths` merely creates the tabs; the
 * documents load asynchronously afterwards, so disarming in the same tick
 * would let a document that crashes the app mid-load be restored again on
 * every launch, forever. Each tab this launch created carries the
 * per-document signal (its webContents finishing or failing the load, or its
 * renderer going away); a document opened into an already-open tab has no
 * fresh load, so the grace timer bounds the wait for those and for any
 * signal that never arrives.
 */
function disarmOnceRestoredLoaded(
  plan: LastSessionConsumption,
  knownTabs: ReadonlySet<string>,
): void {
  const completedWrite = plan.completedWrite
  if (!completedWrite) return
  const created = (tabManager?.list() ?? []).map((tab) => tab.id).filter((id) => !knownTabs.has(id))
  const release = scheduleRestoreRelease({
    write: () => {
      pendingRestoreRelease = null
      try {
        writeAppSettings(APP_SETTINGS_PATH(), completedWrite)
      } catch (err) {
        console.warn('[shell] could not disarm the session restore:', err)
      }
    },
    expected: created.length,
    schedule: (fn, ms) => setTimeout(fn, ms),
    cancel: (timer) => clearTimeout(timer as ReturnType<typeof setTimeout>),
  })
  pendingRestoreRelease = release
  for (const id of created) {
    watchRestoreLoadSignals(tabManager?.webContentsForTab(id), release)
  }
}

app.on('window-all-closed', () => {
  // A headless export destroys its hidden window between documents; only
  // runHeadlessExportEntry decides when that run is over.
  if (headlessArgv.kind !== 'none') return
  if (process.platform !== 'darwin') app.quit()
})

app.on('before-quit', () => {
  // No close prompt may fall through to "Save" during shutdown
  markSheetsShuttingDown()
  stopSheetsSidecar()
  // release the MCP port synchronously (macOS keeps the process alive after
  // the last window closes, so window-all-closed is not enough)
  stopMcpSync()
  // a quit path that skips the window 'closed' event must not leave a
  // still-armed restore behind: it would count as a crashed attempt at the
  // next launch (review of genoffice#2905). Idempotent with the closed-handler flush.
  pendingRestoreRelease?.flush()
})

// after every window has closed, so the shell window's own 'closed' republish cannot revive the file
app.on('will-quit', () => {
  fileIndexer?.stop()
  fileIndexStore?.close()
  stopAuthWatch?.()
  for (const watcher of folderWatchers.values()) watcher.close()
  controlServer?.close()
  // a second instance that lost the lock quits too; it must not delete the running editor's list
  if (ownsOpenDocumentsRegistry) clearOpenDocuments(OPEN_DOCUMENTS_PATH())
})
