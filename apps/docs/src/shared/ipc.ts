// Modified for ForaOffice from GenOffice v0.12.852.
import type { DocsErrorCode, DocsSaveOutcome } from './operation-result'
import type { Lang } from '@genoffice/i18n'

export const PDF_PRINT_GROUP_PAGES = 10

export interface ImageExportTarget {
  rasterBatches?: true
  dir: string
  pdfPath: string
  /** This host supports bounded binary reads and discard-only temp cleanup. */
  chunkedPdf?: true
}

export type ImageExportBatch =
  | { pdfPath: string; finish: true }
  | {
      pdfPath: string
      baseName: string
      first: number
      pages: number
      total: number
      w: number
      h: number
      scale: number
    }

export interface OpenFileResult {
  path: string
  name: string
  /** one-shot URL serving the docx bytes (fetch it exactly once) */
  dataUrl: string
  /** sha256 of the original file; original archived under this hash */
  hash: string
  /** the on-disk file is password protected (opened via decrypt; saves re-encrypt) */
  encrypted?: boolean
  /** content came from a newer crash-recovery copy and still needs an explicit save */
  recovered?: boolean
  /** Authored prefix and pending save inputs for this exact source revision. */
  openingRecovery?: ArrayBuffer
  openingRecoveryToken?: string
  /** Hosted content has identity and bytes independently of a filesystem path. */
  hosted?: import('./document-host').DocsHostedIdentity
  data?: ArrayBuffer
}

/** Password-protected (ECMA-376 encrypted) docx: the renderer prompts for the
 *  open password and retries via openDocxDecrypt. */
export interface OpenFileNeedsPassword {
  needsPassword: true
  path: string
  name: string
}

export type OpenDocxResult = OpenFileResult | OpenFileNeedsPassword | null

/** result of an openDocxDecrypt attempt; wrong-password keeps the prompt open */
export type DecryptOpenResult =
  | { ok: true; result: OpenFileResult }
  | { ok: false; reason: 'wrong-password' | 'unsupported' | 'error'; error?: string }

export interface PickImageResult {
  /** raw image bytes, base64 encoded */
  base64: string
  mime: 'image/png' | 'image/jpeg' | 'image/gif'
  name: string
}

// ---- mail merge (genoffice#2097) ----

/** a recipient list read from a local .xlsx or .csv */
export interface MergeDataSource {
  /** absolute path of the file the records came from */
  path: string
  /** the file's name, for the UI */
  name: string
  /** the column names, in file order */
  fields: string[]
  /** one entry per record */
  records: Record<string, string>[]
}

/** the answer to a data-source pick: null when the user canceled the dialog */
export type MergeDataSourceResponse =
  { ok: true; source: MergeDataSource } | { ok: false; error: string } | null

/** one merged document, ready to be written */
export interface MergeOutputFile {
  /** the file name, without a folder */
  name: string
  /** the .docx bytes */
  data: ArrayBuffer
}

/** where the merged documents go: one file for all records, one per record, a
 * label sheet, or one envelope per record */
export type MergeOutputMode = 'single' | 'perRecord' | 'labels' | 'envelopes'

export interface MergeOutputRequest {
  mode: MergeOutputMode
  files: MergeOutputFile[]
}

export interface MergeOutputResponse {
  ok: boolean
  /** the file that was written (single mode) */
  path?: string
  /** the folder the files went into (per-record mode) */
  folder?: string
  /** how many documents were written */
  count?: number
  /** the user closed the dialog without choosing */
  canceled?: boolean
  error?: string
}

// ---- AI provider settings/config/streaming: canonical types live in @genoffice/ai-provider ----

import type {
  AiChatRequest,
  AiChatResponse,
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
  GenSparkAccountStatus,
} from '@genoffice/ai-provider'
import type {
  DocsHeadlessReport,
  DocsHeadlessTarget,
  DocsOutputProgress,
  DocsOutputRequest,
  DocsOutputResult,
  DocsOutputSelection,
} from './document-output'
import type { FaceVerticalMetrics } from '@genoffice/font-metrics'
import type { AiPanelPrefs } from '@genoffice/ui'

export type { FaceVerticalMetrics }

export type {
  AiChatRequest,
  AiChatResponse,
  AiProviderConfig,
  AiProviderId,
  AiProviderMeta,
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
  GenSparkAccountStatus,
} from '@genoffice/ai-provider'

// ---- agent protocol: canonical types live in @genoffice/agent-core ----

export type {
  AgentMessage,
  AgentToolCall,
  AgentToolDef,
  AgentToolResult,
} from '@genoffice/agent-core'

// ---- PDF export ----

/**
 * In-document link to stamp into an exported PDF as a GoTo annotation. All
 * coordinates are fractions of the page box (top-left origin) so the main
 * process can scale them to whatever page size Chromium produced.
 */
export interface PdfInternalLink {
  page: number
  x: number
  y: number
  w: number
  h: number
  toPage: number
  toY: number
}

// ---- Markdown export ----

export interface MarkdownImage {
  /** file name inside the media folder */
  name: string
  /** data: URL or lazy docx-media URL the main process resolves */
  src: string
}

/**
 * Folder token the Markdown references pictures under; the writer swaps it
 * for the real `<file>_files` folder once the save path is known. User text
 * can never spell it: `_` is escaped on the way out.
 */
export const MARKDOWN_MEDIA_DIR_TOKEN = '__genoffice_media__'

// ---- chat attachments (local files fed to the agent via tools) ----

/** Image attachment extensions: no text extraction; read as base64 on send and passed to the model as a multimodal image with the user message */
export const ATTACHMENT_IMAGE_EXTS = new Set(['png', 'jpg', 'jpeg', 'gif', 'webp'])

export interface AttachmentMeta {
  /** absolute local path; the file never leaves the machine */
  path: string
  name: string
  /** lowercased extension without the dot */
  ext: string
  sizeBytes: number
}

export interface AttachmentAddResult {
  accepted: AttachmentMeta[]
  /** per-file rejection messages (too large / unsupported type / unreadable) */
  rejected: string[]
}

export interface AttachmentReadResult {
  ok: boolean
  error?: string
  name?: string
  /** total characters of the extracted text */
  totalChars?: number
  /** requested slice */
  text?: string
  offset?: number
}

/** an image attachment read as raw bytes for multimodal input (files:read-image) */
export interface AttachmentImageResult {
  ok: boolean
  /** raw base64 (no data: URL prefix) */
  base64?: string
  mime?: string
  error?: string
}

/** an open docs tab, for View → Switch Tab */
export interface DocsTabInfo {
  id: string
  title: string
  focused: boolean
}

/** commands dispatched from the native application menu to the renderer */
export type MenuCommand =
  | 'new'
  | 'open'
  | 'open-path'
  | 'save'
  | 'save-as'
  | 'name-with-ai'
  | 'undo'
  | 'redo'
  | 'zoom-in'
  | 'zoom-out'
  | 'zoom-100'
  | 'zoom-set'
  | 'zoom-page-width'
  | 'zoom-whole-page'
  | 'zoom-multi-page'
  | 'toggle-ai'
  | 'toggle-dark'
  | 'insert-table'
  | 'insert-image'
  | 'insert-page-break'
  | 'insert-link'
  | 'insert-equation'
  | 'insert-comment'
  | 'font-dialog'
  | 'paragraph-dialog'
  | 'bold'
  | 'italic'
  | 'underline'
  | 'align-left'
  | 'align-center'
  | 'align-right'
  | 'align-justify'
  | 'page-setup'
  | 'find'
  | 'replace'
  | 'goto'
  | 'print'
  | 'preview-pdf'
  | 'export-pdf'
  | 'export-html'
  | 'export-markdown'
  | 'export-images'
  | 'word-count'
  | 'autocorrect-options'
  | 'preferences'
  | 'table-insert-cells'
  | 'table-insert-rows-above'
  | 'table-insert-rows-below'
  | 'table-insert-cols-left'
  | 'table-insert-cols-right'
  | 'table-delete-table'
  | 'table-delete-columns'
  | 'table-delete-rows'
  | 'table-delete-cells'
  | 'table-select-table'
  | 'table-select-column'
  | 'table-select-row'
  | 'table-select-cell'
  | 'table-merge-cells'
  | 'table-split-cells'
  | 'table-split-table'
  | 'table-autofit-contents'
  | 'table-autofit-window'
  | 'table-autofit-fixed'
  | 'table-distribute-rows'
  | 'table-distribute-columns'
  | 'table-repeat-header'
  | 'table-gridlines'
  | 'table-properties'
  | 'ai-proofread'
  | 'shortcuts'

export type UiTheme = 'light' | 'dark' | 'system'

/**
 * Document page theme preference (genoffice#1811): what the canvas/paper does relative
 * to the UI theme. 'follow' keeps the previous single-theme behavior.
 */
export type DocTheme = 'follow' | 'light' | 'dark'

/** shell-wide AutoSave default; updatedAt is 0 until the user has ever set it */
export interface AutoSaveDefault {
  on: boolean
  updatedAt: number
}

/** target file type of the AI create_document tool */
export type CreateDocumentType = 'docx' | 'pdf' | 'md' | 'html'

export interface CreateDocumentRequest {
  type: CreateDocumentType
  /** file name stem (sanitized main-side) */
  title: string
  /** docx/pdf: restricted HTML; md: Markdown source; html: a complete HTML document */
  content: string
}

export interface CreateDocumentResult {
  ok: boolean
  opened?: boolean
  errorCode?: DocsErrorCode
  /** An acknowledged creation is an independent effect; null means its outcome is unknown. */
  committed?: boolean | null
  /** the created file, when it is written directly (pdf/md); docx opens as a new tab that saves itself */
  path?: string
  error?: string
}

/** AI-authored content queued for a docs tab spawned by create_document */
export interface AiDocContent {
  title: string
  html: string
  targetPath?: string
  creationId?: string
}

export type ZoteroCommand =
  'addEditCitation' | 'addEditBibliography' | 'refresh' | 'setDocPrefs' | 'removeCodes'

export type ZoteroCommandErrorCode =
  'connection-refused' | 'unsupported-command' | 'operation-failed'

export interface ZoteroCommandResult {
  ok: boolean
  errorCode?: ZoteroCommandErrorCode
  error?: string
}

export interface ZoteroRendererRequest {
  requestId: string
  command: string
  args: unknown[]
}

export interface ZoteroRendererResponse {
  requestId: string
  ok: boolean
  result?: unknown
  error?: string
}

/**
 * MCP bridge: an editor command pushed from the shell main process into a docs
 * tab so an external agent drives the *visible* editor instead of writing a file
 * behind it. `insert_content` / `replace_blocks` / `apply_ops` / `insert_picture` /
 * `read_document` reuse the built-in agent's tool executors; `save_document` writes
 * the live document to an explicit path.
 */
export type McpEditorCommand =
  | 'insert_content'
  | 'replace_blocks'
  | 'apply_ops'
  | 'insert_picture'
  | 'read_document'
  | 'save_document'
  | 'execute_tool'
  | 'list_tools'
  | 'cancel_operation'
  | 'close_caller'

export interface McpCommandMessage {
  requestId: string
  /** Assigned by the MCP transport, never accepted from tool input. */
  callerId?: string
  /** Host-assigned action scope; not a model-supplied document selector. */
  bindingId?: string
  command: McpEditorCommand
  payload: unknown
}

export interface McpCommandResult {
  requestId: string
  ok: boolean
  result?: unknown
  error?: string
}

export interface McpSaveResult {
  ok: boolean
  path?: string
  error?: string
  errorCode?: DocsErrorCode
  passwordIntentPending?: boolean
  dataUrl?: string
  /** null means IO began but its outcome could not be confirmed. */
  committed?: boolean | null
}

/** Chromium's misspelling data for a claimed body right-click (`seq` = the claim it answers) */
export interface ContextMenuRequest {
  seq: number
  misspelledWord: string
  suggestions: string[]
}

export interface SpellLanguages {
  active: string[]
  /** empty on macOS: the OS checker picks the language itself */
  available: string[]
}

export type PrintDuplex = 'simplex' | 'longEdge' | 'shortEdge'

/** job options from the in-app print dialog; deviceName null = system dialog, '' = OS default printer */
export interface PrintJobOptions {
  deviceName: string | null
  copies?: number
  collate?: boolean
  duplex?: PrintDuplex
}

/** the document's own paper size in twips, read off the pagination preview's
 * first sheet: the CUPS print route bakes printToPDF pages at this size
 * instead of Chromium's Letter default. Optional — absent falls back. */
export interface PrintPaper {
  widthTwips: number
  heightTwips: number
}

export interface PrinterInfo {
  name: string
  displayName: string
}

/** Model and account services belong to the native Agent application adapter. */
export interface DocsNativeAgentApi {
  getAiSettings(): Promise<AiSettings>
  setAiSettings(settings: AiSettings): Promise<void>
  /** ai-settings.json was rewritten by any renderer; re-read it */
  onAiSettingsChanged(handler: () => void): () => void
  /** shell only: switch to Home and open Settings › AI Model (rejects in standalone) */
  openAiModelSettings(): Promise<void>
  aiChat(request: AiChatRequest): Promise<AiChatResponse>
  /** start a streaming AI call; deltas arrive via onAiStream with the same requestId */
  aiStream(request: AiStreamRequest): Promise<void>
  aiStreamCancel(requestId: string): Promise<void>
  /** Genspark account status (gsk login state); withEmail also returns the email (needs a network request, slower) */
  aiGskStatus(withEmail?: boolean): Promise<GenSparkAccountStatus>
  /** Open the browser to log in to Genspark (fire-and-forget; aiGskStatus flips to logged-in when done) */
  aiGskLogin(): Promise<void>
  webSearch(
    query: string,
    maxResults?: number,
  ): Promise<{
    results: Array<{ title: string; url: string; snippet: string }>
    answer?: string
    method: string
    /** failure reason when method === 'error' */
    error?: string
  }>
  imageSearch(
    query: string,
    maxResults?: number,
  ): Promise<{
    images: Array<{
      title: string
      imageUrl: string
      sourceUrl: string
      source: string
      width?: number
      height?: number
    }>
    method: string
    /** failure reason when method === 'error' */
    error?: string
  }>
  /** media understanding (image/audio/video) via the configured media provider; returns analysis text */
  analyzeMedia(op: {
    mediaUrls: string[]
    requirements: string
  }): Promise<{ text?: string; error?: string }>
  /** AI image generation via the Genspark cloud channel (requires login + cloud tools) */
  aiGenerateImage(op: {
    prompt: string
    aspectRatio?: string
  }): Promise<{ url?: string; error?: string }>
  /** subscribe to AI stream chunks; returns unsubscribe */
  onAiStream(handler: (chunk: AiStreamChunk) => void): () => void
}

/** Native preload combines both roles; the embedded editor receives DocsEditorApi only. */
export interface DesktopApi extends DocsEditorApi, DocsNativeAgentApi {}

export interface DocsEditorApi {
  /** Authorized local paths and opaque host asset references; absent means unavailable. */
  readImageSource?(source: { path: string } | { asset: string }): Promise<PickImageResult | null>
  /** Optional host lifecycle notification for file protections across native services. */
  reportDocumentPath?(path: string | null): void
  /** A host-created Word view acknowledges the actual first-save result. */
  reportCreatedDocument(result: { creationId: string; outcome: DocsSaveOutcome }): void
  /** current UI language (persisted by the shell in app-settings.json) */
  getLanguage(): Promise<Lang>
  /** OS regional-settings locale (BCP 47); Word derives the new-document paper size from it */
  getSystemLocale(): Promise<string>
  /** language switched from the shell home page */
  onLanguageChanged(handler: (lang: Lang) => void): () => void
  /** current UI theme preference (persisted by the shell in app-settings.json) */
  getTheme(): Promise<UiTheme>
  /** theme switched from the shell home page */
  onThemeChanged(handler: (theme: UiTheme) => void): () => void
  /** current document page theme preference (genoffice#1811, persisted by the shell in app-settings.json) */
  getDocumentTheme(): Promise<DocTheme>
  /** document page theme switched from the shell home page */
  onDocumentThemeChanged(handler: (theme: DocTheme) => void): () => void
  /** shell-wide AutoSave default (see useAutoSavePref) */
  getAutoSaveDefault(): Promise<AutoSaveDefault>
  onAutoSaveDefaultChanged(handler: (value: AutoSaveDefault) => void): () => void
  /** author of comments and tracked changes (Settings → General, falling back to the OS account) */
  getAuthorName(): Promise<string>
  onAuthorNameChanged(handler: (name: string) => void): () => void
  /** AI panel text size + chat-input spellcheck (Settings → General in the shell) */
  getAiPanelPrefs(): Promise<AiPanelPrefs>
  setAiPanelPrefs(patch: Partial<AiPanelPrefs>): Promise<AiPanelPrefs>
  onAiPanelPrefsChanged(handler: (prefs: AiPanelPrefs) => void): () => void
  /** press on the shell chrome (tab strip is a sibling WebContentsView whose
   *  clicks produce no DOM event here) — dismiss open popovers */
  onChromePressed(handler: () => void): () => void
  /** invoke Zotero's word-processor integration and service its document callbacks */
  zoteroCommand(command: ZoteroCommand): Promise<ZoteroCommandResult>
  onZoteroRequest(handler: (request: ZoteroRendererRequest) => void): () => void
  respondToZotero(response: ZoteroRendererResponse): void
  openDocx(): Promise<OpenDocxResult>
  openDocxPath(path: string): Promise<OpenDocxResult>
  confirmDocumentReplace(): Promise<boolean>
  /** decrypt-and-open a password-protected docx (path from a needsPassword result) */
  openDocxDecrypt(path: string, password: string): Promise<DecryptOpenResult>
  /** w:altChunk HTML rendered through html2docx in a hidden window; null when conversion fails */
  convertAltChunkHtml(html: string): Promise<Uint8Array | null>
  /** Review > Protect: set (or clear with null) the desired next-save password;
   *  filePath null = document not saved yet, applied on its first successful save */
  setDocPassword(filePath: string | null, password: string | null): Promise<{ ok: boolean }>
  /** snapshot the current intent sequence before replacement cleanup is queued */
  docPasswordIntentRevision(): Promise<number>
  /** discard prior-document intents through a captured revision */
  discardDocPasswordIntents(throughRevision: number): Promise<{ ok: boolean }>
  /** mark the renderer ready and consume a file passed by Finder/Explorer at launch */
  consumePendingOpenDocx(): Promise<OpenDocxResult>
  /** Claim a file assigned to this tab while the editor UI starts. */
  consumeQueuedTabOpenDocx?(): Promise<{ result: OpenDocxResult } | null>
  /** returns true when this tab was created via "New Document" and should start blank */
  consumeNewBlankDoc(): Promise<boolean>
  /** AI-authored content queued for this tab by create_document; one-shot, null when none */
  consumeAiDocContent(): Promise<AiDocContent | null>
  /** Headless export mode: the path and format this hidden renderer must export, null in normal use */
  consumeHeadlessExport(): Promise<DocsHeadlessTarget | null>
  /** Native transports for the SDK's document output capability. */
  selectDocumentOutput?(request: DocsOutputSelection): Promise<string | null>
  runDocumentOutput?(request: DocsOutputRequest): Promise<DocsOutputResult>
  cancelDocumentOutput?(id: string): void
  onDocumentOutputProgress?(
    listener: (id: string, progress: DocsOutputProgress) => void,
  ): () => void
  reportDocumentOutputProgress?(progress: DocsOutputProgress): void
  /** Headless export mode: report the export outcome so the main process can quit */
  headlessExportDone(result: DocsHeadlessReport): void
  /** AI create_document: build a new standalone file and open it in a new tab */
  createDocument(request: CreateDocumentRequest): Promise<CreateDocumentResult>
  /** receive documents opened from Finder/Explorer while the app is running */
  onOpenDocx(handler: (result: Exclude<OpenDocxResult, null>) => void): () => void
  /** File was renamed externally (renamed in the shell Home list) — pushes old and new paths; renderer syncs its save path and title bar */
  onRenamedDocx(handler: (paths: { oldPath: string; newPath: string }) => void): () => void
  /** auto=true marks an autosave: an externally modified file then fails with
   *  reason 'external-modified' instead of prompting (manual saves get an
   *  Overwrite/Cancel dialog in the main process) */
  saveDocx(
    path: string,
    data: ArrayBuffer,
    auto?: boolean,
  ): Promise<{
    ok: boolean
    error?: string
    reason?: 'external-modified'
    /** a newer password choice arrived after this save's snapshot */
    passwordIntentPending?: boolean
    /** one-shot URL of the saved document in full when an encrypted save absorbed
     *  lazily served pictures: the renderer reparses from it and leaves lazy mode */
    dataUrl?: string
  }>
  /** crash-recovery copy of a dirty document, stored under userData */
  writeRecoveryCopy(path: string, data: ArrayBuffer): Promise<{ ok: boolean }>
  writeOpeningRecovery?(path: string, token: string, data: ArrayBuffer): Promise<{ ok: boolean }>
  /** tab closed but webContents kept alive (shell freeze workaround) — stop background timers */
  onTeardown(handler: () => void): () => void
  /** one trusted space keystroke into this webContents — the only thing that
   *  makes Blink respell existing text after the spellcheck attribute turns
   *  back on (r168); the caller pauses the PM DOM observer and removes the
   *  space again by script */
  respellKick(): Promise<void>
  /** append one line to userData/spell-diag.log (size-capped) — field
   *  spellcheck failures are intermittent and platform-bound, so the
   *  toggle/kick lifecycle keeps a trace support can ask users for */
  spellDiag(line: string): void
  /** opt this renderer into claiming right-clicks: claimed clicks get no native menu */
  armContextMenu(): void
  /** synchronous, from the DOM contextmenu handler: the React menu answers this
   *  right-click, so Blink's request for it must not pop the native menu */
  claimContextMenu(seq: number): void
  /** Chromium's misspelling data for a claimed click */
  onContextMenuRequest(handler: (request: ContextMenuRequest) => void): () => void
  spellAddWord(word: string): Promise<boolean>
  /** Word's Ignore All: skipped while this document is open, forgotten when it closes */
  spellIgnoreWord(word: string): Promise<boolean>
  /** Blink-side replacement of the misspelled word under the last right-click */
  spellReplace(word: string): Promise<void>
  spellLanguages(): Promise<SpellLanguages>
  spellSetLanguages(langs: string[]): Promise<SpellLanguages>
  /** sourcePath: the document's current path — Save As uses its desired next-save
   *  password and commits that state to the chosen path only after success */
  saveDocxAs(
    defaultName: string,
    data: ArrayBuffer,
    sourcePath?: string | null,
  ): Promise<{
    ok: boolean
    path?: string
    error?: string
    passwordIntentPending?: boolean
    dataUrl?: string
  }>
  /** first save of a new document: silently writes into the default folder, no dialog */
  saveDocxNew(
    defaultName: string,
    data: ArrayBuffer,
  ): Promise<{
    ok: boolean
    path?: string
    error?: string
    passwordIntentPending?: boolean
    dataUrl?: string
  }>
  /** MCP-driven output: write the current document to an explicit absolute path
   *  with no dialog; refuses to replace an existing file unless overwrite is true */
  saveDocxTo(
    path: string,
    data: ArrayBuffer,
    overwrite: boolean,
    sourcePath?: string | null,
  ): Promise<McpSaveResult>
  /** MCP bridge: receive an editor command pushed by the shell main process */
  onMcpCommand(handler: (message: McpCommandMessage) => void): () => void
  /** MCP bridge: report a command's outcome back to the shell main process */
  reportMcpResult(result: McpCommandResult): void
  /** MCP bridge: announce that this tab's editor is ready for commands */
  signalMcpReady(): void
  getRecentFiles(): Promise<string[]>
  pickImage(): Promise<PickImageResult | null>
  /** Mailings tab: pick a local .xlsx or .csv and read it as a recipient list */
  pickMergeDataSource(): Promise<MergeDataSourceResponse>
  /** Mailings tab: write the merged documents (one file, or one per record) */
  writeMergeOutput(request: MergeOutputRequest): Promise<MergeOutputResponse>
  /** vertical metrics of an installed family (exact name match), null when missing */
  fontMetrics(family: string): Promise<FaceVerticalMetrics | null>
  /** shell: switch to Home and open Settings › Integrations (the skills list) */
  openSkillsSettings(): Promise<void>
  /** print the current window; ok=false without error = canceled.
   *  scale: print scale inverting the preview's print zoom (print-zoom.ts).
   *  job: printer/copies/duplex from the in-app dialog; a named printer ('' = OS
   *  default) prints silently, null or omitted opens the system dialog.
   *  paper: the document's own page size in twips (the preview's first sheet),
   *  used by the CUPS print route to size printToPDF's pages */
  print(
    scale?: number,
    job?: PrintJobOptions,
    paper?: PrintPaper,
  ): Promise<{ ok: boolean; error?: string }>
  /** installed printers for the in-app print dialog */
  listPrinters(): Promise<PrinterInfo[]>
  getPrintPaper?(job: PrintJobOptions): Promise<PrintPaper | null>
  printPdfParts?(
    parts: string[],
    job: PrintJobOptions,
    paper: PrintPaper,
  ): Promise<{ ok: boolean; error?: string }>
  /** render the document to PDF and ask where to save; size in twips.
   *  outPath is only honored when a previous export dialog chose that exact path */
  exportPdf(
    defaultName: string,
    pageWidthTwips: number,
    pageHeightTwips: number,
    outPath?: string,
    scale?: number,
    links?: PdfInternalLink[],
  ): Promise<{ ok: boolean; path?: string; error?: string }>
  exportHtml(
    defaultName: string,
    html: string,
    outPath?: string,
  ): Promise<{ ok: boolean; path?: string; error?: string }>
  exportMarkdown(
    defaultName: string,
    markdown: string,
    images: MarkdownImage[],
    outPath?: string,
  ): Promise<{ ok: boolean; path?: string; error?: string; imagesDropped?: number }>
  /** Mixed paper-size export: produce a set of PDF bytes (base64) at given sizes per the current print layout */
  printPdfBuffer(
    pageWidthTwips: number,
    pageHeightTwips: number,
    scale?: number,
  ): Promise<{ ok: boolean; base64?: string; error?: string }>
  /** Merge grouped PDF fragments in order and write to disk (missing outPath opens
   *  the save dialog; a given outPath must come from a previous export dialog) */
  saveMergedPdf(
    defaultName: string,
    base64Parts: string[],
    outPath?: string,
    links?: PdfInternalLink[],
  ): Promise<{ ok: boolean; path?: string; error?: string }>
  /** Export as images: the folder picker plus a pre-authorized temp PDF path the
   *  regular PDF export writes to silently (no reveal, no open) */
  pickExportImagesTarget(): Promise<ImageExportTarget | null>
  exportImageBatch?(
    batch: ImageExportBatch,
  ): Promise<{ ok: boolean; error?: string; retryCapture?: boolean }>
  readExportPdfChunk?(
    pdfPath: string,
    offset: number,
  ): Promise<{ data: Uint8Array; fileSize: number }>
  /** Read back and delete the temp PDF written for an image export */
  takeExportPdf(
    pdfPath: string,
    discardOnly?: boolean,
  ): Promise<{ ok: boolean; base64?: string; error?: string }>
  /** Write one page PNG into the folder chosen by pickExportImagesTarget */
  writeExportImage(
    dir: string,
    fileName: string,
    pngBase64: string,
  ): Promise<{ ok: boolean; path?: string; error?: string }>
  /** Save a picture the renderer displays (data URL) through a Save dialog */
  saveImageAs(src: string): Promise<{ ok: boolean; path?: string; error?: string }>
  /** Native context menu "View Image" on a chrome surface such as the AI panel */
  onViewImage(handler: (src: string) => void): () => void
  fetchImage(url: string): Promise<{ base64: string; mime: string } | null>
  /** file picker for chat attachments (multi-select) */
  pickAttachments(): Promise<AttachmentAddResult | null>
  /** validate dropped paths and return attachment metadata */
  addAttachmentPaths(paths: string[]): Promise<AttachmentAddResult>
  /** persist a pasted clipboard image (no local path) to a temp file and add it as an attachment */
  addPastedImage(data: ArrayBuffer, ext: string): Promise<AttachmentAddResult>
  /** copy an embedded picture to the OS clipboard as a real bitmap + <img>
   *  html (r136: copying an image exported only the protected placeholder) */
  copyImageToClipboard(dataUrl: string, metaJson?: string): Promise<boolean>
  /** read a slice of the extracted text of an attachment */
  readAttachment(path: string, offset: number, maxChars: number): Promise<AttachmentReadResult>
  /** read an image attachment as base64 for multimodal input (≤5MB) */
  readAttachmentImage(path: string): Promise<AttachmentImageResult>
  /** the reader's starred files as the AI's knowledge base */
  kbList(): Promise<
    Array<{
      path: string
      folder: string
      folderPath: string
      name: string
      ext: string
      sizeBytes: number
    }>
  >
  /** full-text search over the starred set; q capped like the home search box */
  kbSearch(query: {
    q: string
    limit?: number
  }): Promise<Array<{ path: string; name: string; ext: string; folder: string; snippet: string }>>
  /** one page of a starred file's parsed text (path must be in kbList) */
  kbRead(
    path: string,
    offset: number,
  ): Promise<{ text: string; totalChars: number; offset: number }>

  /** absolute path of a File dropped onto the window (Electron webUtils) */
  getPathForFile(file: File): string
  /** View → New Tab: open another docs tab, optionally loading the same document */
  openNewTab(openPath?: string | null): Promise<void>
  /** open any shell-routed document path (an AI answer's filenav citation) */
  openSourcePath(path: string): Promise<void>
  /** all open docs tabs, for View → Switch Tab */
  listDocsTabs(): Promise<DocsTabInfo[]>
  focusDocsTab(id: string): Promise<void>
  /** subscribe to native menu commands; returns unsubscribe */
  onMenuCommand(handler: (command: MenuCommand, payload?: string) => void): () => void
  /** Close guard: main process queries pre-close state (dirty flag + autosave switch; if autosave is on, save silently without a dialog) */
  onCloseCheck(handler: () => void): () => void
  reportCloseCheck(state: {
    dirty: boolean
    autoSave: boolean
    filePath?: string | null
    opening?: 'loading' | 'failed'
  }): void
  /** Close guard chose "Save": main process asks the renderer to run the full save flow */
  onCloseSaveRequest(handler: (recovery?: true) => void): () => void
  reportCloseSaveResult(ok: boolean): void
  /** keep the native View menu's checkbox items in sync with renderer state */
  reportViewMenuState(state: { aiSidebar: boolean; darkCanvas: boolean }): void
  /** the skills the user installed (userData/skills), for the AI panel's skills skill */
  skillsList(): Promise<UserSkillEntry[]>
  /** the body of one installed skill, by name — the main process resolves the path */
  skillText(name: string): Promise<string>
  /** run the bundled genoffice CLI; failures come back as ok:false, never a throw */
  runCli(args: string[]): Promise<UserCliRun>
}

export interface UserSkillEntry {
  name: string
  description: string
  relevant: boolean
}

export interface UserCliRun {
  ok: boolean
  /** Independent file effect; null when a failed/terminated child cannot confirm its outcome. */
  committed?: boolean | null
  /** process exit code, or -1 when the process never started */
  code: number
  json?: {
    status: string
    command: string | null
    code?: number
    summary?: string
    output_path?: string
    message?: string
  }
  stdout: string
  stderr: string
  /** where relative paths resolved; absent in a window with no document and no save folder */
  cwd?: string
  /** the folders the CLI may read and write */
  allowedRoots?: string[]
}

/** mirrors VIEW_IMAGE_CHANNEL in @genoffice/electron-utils (kept literal so the preload stays free of main-only deps) */
export const VIEW_IMAGE_CHANNEL = 'genoffice:view-image'
