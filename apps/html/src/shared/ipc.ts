import type { AiPanelPrefs } from '@genoffice/ui'
import type { HeadlessExportTarget } from '@genoffice/electron-utils/headless-export'
import type { Lang } from '@genoffice/i18n'
import type {
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
  GenSparkAccountStatus,
} from '@genoffice/ai-provider'

export const HTML_CHANNELS = {
  consumePending: 'html:consume-pending',
  previewUpdate: 'html:preview-update',
  previewInfo: 'html:preview-info',
  presentFullScreen: 'html:present-fullscreen',
  presentNewTab: 'html:present-new-tab',
  readFile: 'html:read-file',
  save: 'html:save',
  saveRequest: 'html:save-request',
  saveRequestAck: 'html:save-request-ack',
  readTextRequest: 'html:read-text-request',
  readTextResult: 'html:read-text-result',
  dirtyChanged: 'html:dirty-changed',
  closeSaveRequest: 'html:close-save-request',
  closeSaveResult: 'html:close-save-result',
  fileRenamed: 'html:file-renamed',
  fileChangedOnDisk: 'html:file-changed-on-disk',
  ackFileChangedOnDisk: 'html:ack-file-changed-on-disk',
  provisionalTitle: 'html:provisional-title',
  pickImage: 'html:pick-image',
  saveImage: 'html:save-image',
  readImage: 'html:read-image',
  fetchImage: 'html:fetch-image',
  exportRequest: 'html:export-request',
  exportDocx: 'html:export-docx',
  exportPdf: 'html:export-pdf',
  exportHtml: 'html:export-html',
  consumeHeadlessExport: 'html:consume-headless-export',
  headlessExportDone: 'html:headless-export-done',
  printRequest: 'html:print-request',
  nameWithAiRequest: 'html:name-with-ai-request',
  printHtml: 'html:print-html',
  aiGenerateImage: 'html:ai-generate-image',
  filesPick: 'html:files-pick',
  filesAdd: 'html:files-add',
  filesAddPastedImage: 'html:files-add-pasted-image',
  filesRead: 'html:files-read',
  filesReadImage: 'html:files-read-image',
  getLanguage: 'app:get-language',
  languageChanged: 'app:language-changed',
  getTheme: 'app:get-theme',
  themeChanged: 'app:theme-changed',
  getAutoSaveDefault: 'app:get-auto-save-default',
  autoSaveDefaultChanged: 'app:auto-save-default-changed',
  getAiPanelPrefs: 'app:get-ai-panel-prefs',
  aiPanelPrefsChanged: 'app:ai-panel-prefs-changed',
} as const

export type UiTheme = 'light' | 'dark' | 'system'

/** shell-wide AutoSave default; updatedAt is 0 until the user has ever set it */
export interface AutoSaveDefault {
  on: boolean
  updatedAt: number
}

// ---- chat attachments (local files fed to the agent via tools) ----

/** image attachments skip text extraction: read as base64 on send and passed to the model with the user message */
export const ATTACHMENT_IMAGE_EXTS = new Set(['png', 'jpg', 'jpeg', 'gif', 'webp'])

export interface AttachmentMeta {
  path: string
  name: string
  ext: string
  sizeBytes: number
}

export interface AttachmentAddResult {
  accepted: AttachmentMeta[]
  /** per-file reasons, already localized */
  rejected: string[]
}

export interface AttachmentReadResult {
  ok: boolean
  name?: string
  totalChars?: number
  offset?: number
  text?: string
  error?: string
}

export interface AttachmentImageResult {
  ok: boolean
  base64?: string
  mime?: string
  error?: string
}

export type SaveMode = 'save' | 'saveAs'

export interface SaveHtmlRequest {
  /** full document text (frontmatter included) */
  text: string
  /** Authored image paths in document order; the main process validates every path. */
  imageSources: string[]
  mode: SaveMode
  /**
   * Silent first save for an untitled document (AI auto-naming): saves to a
   * unique path under Documents derived from this name, without a dialog.
   * Ignored when the document already has a path.
   */
  suggestedName?: string
  /** Default file name offered by the save dialog of an untitled document */
  defaultName?: string
  /** write even though the file changed on disk since it was loaded or last saved */
  overwrite?: boolean
}

export type SaveHtmlResult =
  | {
      ok: true
      path: string
      /** Save As may relocate local images into the new document's assets directory. */
      imageRewrites?: Array<{ from: string; to: string }>
    }
  | { ok: true; canceled: true }
  | { ok: false; error: string; conflict?: true }

/** AI channels are app-wide shared ipcMain handlers (shell registers via docs-main registerAiIpc); pass-through only */
export const AI_CHANNELS = {
  getSettings: 'ai:get-settings',
  setSettings: 'ai:set-settings',
  settingsChanged: 'ai:settings-changed',
  openModelSettings: 'ai:open-model-settings',
  gskStatus: 'ai:gsk-status',
  stream: 'ai:stream',
  streamChunk: 'ai:stream-chunk',
  streamCancel: 'ai:stream-cancel',
  webSearch: 'ai:web-search',
  imageSearch: 'ai:image-search',
} as const

export interface WebSearchResult {
  answer?: string
  results: Array<{ title: string; url: string; snippet: string }>
  method: string
  /** failure reason when method === 'error' */
  error?: string
}

export interface ImageSearchResult {
  images: Array<{ title?: string; imageUrl: string; width?: number; height?: number }>
  method: string
  /** failure reason when method === 'error' */
  error?: string
}

export type ExportFormat = 'pdf' | 'docx' | 'html'

/** Word export: html2docx renders the document in a hidden window and writes native OOXML; the result opens in Docs */
export interface ExportDocxRequest {
  /** the document text */
  html: string
  /** file name (no extension) suggested in the dialog */
  suggestedName: string
  /** headless export mode only: write here instead of opening the save dialog */
  outPath?: string
}

export interface ExportPdfRequest {
  /** self-contained print HTML */
  html: string
  suggestedName: string
  /** headless export mode only: write here instead of opening the save dialog */
  outPath?: string
}

/** Single-file HTML export: local image references inlined as data URLs; opens without the assets/ folder */
export interface ExportHtmlRequest {
  /** the document text */
  html: string
  suggestedName: string
  /** headless export mode only: write here instead of opening the save dialog */
  outPath?: string
}

export type ExportResult =
  | { ok: true; path: string; skipped?: string[] }
  | { ok: true; canceled: true }
  | { ok: false; error: string }

/** Shell menu Print: the renderer hands over the document text, main opens the system dialog */
export interface PrintHtmlRequest {
  /** the document text */
  html: string
}

/** A cancelled job is the user closing the system dialog: an outcome, not a failure,
 * so it must stay silent. Mirrors the `canceled` variant ExportResult already uses. */
export type PrintResult = { ok: true } | { ok: true; canceled: true } | { ok: false; error: string }

export interface ImageData {
  base64: string
  mime: 'image/png' | 'image/jpeg' | 'image/gif'
}

/** API exposed by preload to the renderer (window.htmlApi) */
export interface HtmlApi {
  /** buffer bridge: the shell versions panel asks for the live editor text;
   *  answer with versionsBufferReply (2026-12-24 unified panel) */
  onVersionsBufferRequest(
    handler: (reqId: string, purpose: 'stats' | 'diff' | 'commit') => void,
  ): () => void
  versionsBufferReply(
    reqId: string,
    bytes: Uint8Array | null,
    text: string | null,
    dirty: boolean,
  ): void
  /** Take the md path pending for this view (queued at tab creation); null = new untitled document */
  consumePending(): Promise<string | null>
  /** open any shell-routed document path (an AI answer's filenav citation) */
  openSourcePath(path: string, opts?: { page?: number }): Promise<void>
  /** open/refresh the shell versions drawer for the active tab's document
   *  (ribbon entry, 2026-12-24); the shell authorizes by active tab */
  versionsToggle(): Promise<unknown>
  /** Headless export mode: the path and format this hidden renderer must export, null in normal use */
  consumeHeadlessExport(): Promise<HeadlessExportTarget | null>
  /** Headless export mode: report the export outcome so the main process can quit */
  headlessExportDone(result: { ok: boolean; error?: string }): void
  /** Read the file as UTF-8 text. Only paths granted to this view are allowed */
  readFile(path: string): Promise<string>
  /** Push the current buffer so html-preview:// serves it to the preview iframe */
  updatePreview(text: string): void
  /** The html-preview:// URL bound to this view (a present tab gets its owner's URL) */
  getPreviewInfo(): Promise<{ url: string }>
  /** Present → Fullscreen: cover the screen in one main-side call (tab-strip bleed, macOS simpleFullScreen) */
  setPresentFullScreen(on: boolean): Promise<void>
  /** Present → New tab: a chrome-free tab (shell) or window (standalone) showing this view's preview */
  presentInNewTab(title: string): Promise<boolean>
  /**
   * Write the document text. With a granted file path the write is atomic
   * (tmp + rename); untitled documents and mode 'saveAs' go through a main-process
   * save dialog first. The resolved path is granted to the view and returned.
   */
  save(request: SaveHtmlRequest): Promise<SaveHtmlResult>
  /** Mirror unsaved-changes state to the main process; drives the save prompt before closing a tab/window */
  setDirty(dirty: boolean): void
  /** Shell menu Save / Save As → renderer serializes and calls save() with the given mode */
  onSaveRequest(handler: (mode: SaveMode) => void): () => void
  /** Resolves a menu-save waiter when doSave exits without ever invoking save() (busy/loading) */
  sendSaveRequestAck(ok: boolean): void
  /**
   * Main process asks for the live document source — the MCP read of an open
   * document, unsaved edits included; reply through sendReadTextResult.
   */
  onReadTextRequest(handler: () => void): () => void
  sendReadTextResult(result: { text: string } | { error: string }): void
  /** Main process picked "Save" in the close prompt → renderer saves and replies via sendCloseSaveResult */
  onCloseSaveRequest(handler: () => void): () => void
  sendCloseSaveResult(ok: boolean): void
  /** The file was renamed on disk (Home list rename) — renderer syncs its display path */
  onFileRenamed(handler: (newPath: string) => void): () => void
  /** Another program wrote the open file; the renderer re-reads and decides whether to reload */
  onFileChangedOnDisk(handler: (path: string) => void): () => void
  /** the renderer has read the changed file and decided; a later save is checked against this version */
  ackFileChangedOnDisk(): void
  /** Name an untitled document's tab before its first save (derived from the user's first AI request) */
  setProvisionalTitle(title: string): void
  /**
   * Pick an image file and copy it into `assets/` next to the open document;
   * returns the relative path to author into the html, or null when the
   * document is untitled or the picker was canceled.
   */
  pickImage(): Promise<string | null>
  /**
   * Persist pasted/dropped image bytes into `assets/` next to the open
   * document; returns the relative path to author, or null when untitled.
   */
  saveImage(data: { base64: string; ext: string }): Promise<string | null>
  /**
   * Read an image referenced by the document for DOCX embedding. Only paths
   * inside the document's directory are allowed; anything else returns null.
   */
  readImage(src: string): Promise<ImageData | null>
  /** file picker for chat attachments (multi-select) */
  pickAttachments(): Promise<AttachmentAddResult | null>
  /** validate dropped paths and return attachment metadata */
  addAttachmentPaths(paths: string[]): Promise<AttachmentAddResult>
  /** persist a pasted clipboard image (no local path) to a temp file and add it as an attachment */
  addPastedImage(data: ArrayBuffer, ext: string): Promise<AttachmentAddResult>
  /** read a slice of the extracted text of an attachment */
  readAttachment(path: string, offset: number, maxChars: number): Promise<AttachmentReadResult>
  /** read an image attachment as base64 for multimodal input */
  readAttachmentImage(path: string): Promise<AttachmentImageResult>
  /** local path of a dropped / pasted File, '' when it has none */
  getPathForFile(file: File): string
  /** Shell menu export → renderer serializes and calls exportDocx/exportPdf */
  onExportRequest(handler: (format: ExportFormat) => void): () => void
  /** Shell menu Print → renderer builds the print HTML and opens the system print dialog */
  onPrintRequest(handler: () => void): () => void
  /** Shell menu Name with AI → renderer asks for a name, then opens Save As with it prefilled */
  onNameWithAiRequest(handler: () => void): () => void
  exportDocx(request: ExportDocxRequest): Promise<ExportResult>
  exportPdf(request: ExportPdfRequest): Promise<ExportResult>
  exportHtml(request: ExportHtmlRequest): Promise<ExportResult>
  /** Shell menu Print → main renders the document and opens the system print dialog */
  printHtml(request: PrintHtmlRequest): Promise<PrintResult>
  getLanguage(): Promise<Lang>
  onLanguageChanged(handler: (lang: Lang) => void): () => void
  getTheme(): Promise<UiTheme>
  onThemeChanged(handler: (theme: UiTheme) => void): () => void
  getAutoSaveDefault(): Promise<AutoSaveDefault>
  onAutoSaveDefaultChanged(handler: (value: AutoSaveDefault) => void): () => void
  /** AI panel text size + chat-input spellcheck (Settings → General in the shell) */
  getAiPanelPrefs(): Promise<AiPanelPrefs>
  setAiPanelPrefs(patch: Partial<AiPanelPrefs>): Promise<AiPanelPrefs>
  onAiPanelPrefsChanged(handler: (prefs: AiPanelPrefs) => void): () => void
  /** press on the shell chrome (tab strip is a sibling WebContentsView whose
   *  clicks produce no DOM event here) — dismiss open popovers */
  onChromePressed(handler: () => void): () => void
  getAiSettings(): Promise<AiSettings>
  setAiSettings(settings: AiSettings): Promise<void>
  /** ai-settings.json was rewritten by any renderer; re-read it */
  onAiSettingsChanged(handler: () => void): () => void
  /** shell only: switch to Home and open Settings › AI Model (rejects in standalone) */
  openAiModelSettings(): Promise<void>
  /** shell only: switch to Home and open Settings › Integrations (the skills list) */
  openSkillsSettings(): Promise<void>
  /** the skills the user installed into GenOffice (userData/skills) */
  skillsList(): Promise<UserSkillEntry[]>
  /** the body of one installed skill, by name — the main process resolves the path */
  skillText(name: string): Promise<string>
  /** Genspark login state (shell-registered ai:gsk-status) — gates generate_image with the cloud-tools toggle */
  aiGskStatus(): Promise<GenSparkAccountStatus>
  aiStream(request: AiStreamRequest): Promise<void>
  aiStreamCancel(requestId: string): Promise<void>
  onAiStream(handler: (chunk: AiStreamChunk) => void): () => void
  /** Main-process web search (Serper/DuckDuckGo via the shared ai:web-search handler) */
  webSearch(query: string, maxResults?: number): Promise<WebSearchResult>
  /** Main-process image search (shared ai:image-search handler) */
  imageSearch(query: string, maxResults?: number): Promise<ImageSearchResult>
  /** Download an image URL in the main process (CORS-free, scheme/target validated) */
  fetchImage(url: string): Promise<ImageData | null>
  /** Genspark cloud image generation (html-owned channel, gsk login required) */
  aiGenerateImage(op: { prompt: string; aspectRatio?: string }): Promise<{
    url?: string
    error?: string
  }>
}

export interface UserSkillEntry {
  name: string
  description: string
  relevant: boolean
}
