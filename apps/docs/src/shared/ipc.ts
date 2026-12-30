import type { ActionCommandId, CommandMenuState } from './commands'
import type { KeyOverrides } from './keybindings'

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
  /** a template picked by New from Template: opens as an untitled document (`path` is '') */
  template?: boolean
  /** a document made in the app that no file holds yet: closing it asks to save */
  unsaved?: boolean
}

/** Password-protected (ECMA-376 encrypted) docx: the renderer prompts for the
 *  open password and retries via openDocxDecrypt. */
export interface OpenFileNeedsPassword {
  needsPassword: true
  path: string
  name: string
  /** a template to start a document from: the retry is openTemplateDecrypt */
  template?: boolean
}

export type OpenDocxResult = OpenFileResult | OpenFileNeedsPassword | null

/** a file of the templates folder, as the template gallery shows it */
export interface TemplateEntry {
  /** file name inside the templates folder */
  name: string
  /** the preview picture the template carries, as a data URL */
  thumbnail?: string
}

/** an Office theme file of the themes folder, as the Themes gallery shows it */
export interface SavedThemeEntry {
  /** file name inside the themes folder */
  name: string
  /** its theme part */
  xml: string
}

export interface SaveThemeResult {
  ok: boolean
  path?: string
  error?: string
}

/** a picked theme file, document or template: `xml` is its theme part, null when it has none; null when canceled */
export type PickThemeResult = { name: string; xml: string | null } | null

/** where the first page is on screen (CSS px of the window), for a template's preview picture */
export interface TemplatePreviewRect {
  x: number
  y: number
  width: number
  height: number
}

/** a .docx picked to be read, not opened: the tab's own document stays what it was */
/** the Styles Organizer's other file: its bytes, and the path changes are written back to */
export type OrganizerFileResult =
  { name: string; path: string; dataUrl: string } | { needsPassword: true } | null
export type PickDocxResult =
  { name: string; path: string; dataUrl: string } | { needsPassword: true } | null
/** a local file picked as a hyperlink target: its file: URL and its name */
export type PickLinkFileResult = { url: string; name: string; path: string } | null

/**
 * Paste link: what a copy made in a saved document that is still open can be linked to.
 * `path` is that document's file; `bookmark` names the copied range once it has been asked for.
 */
export type LinkSourceClaim = { path: string; bookmark?: string } | null

/** what a linked picture can be read from: the three a file holds as they are, and those drawn again as PNG */
export type LinkPictureMime =
  'image/png' | 'image/jpeg' | 'image/gif' | 'image/bmp' | 'image/webp' | 'image/tiff'

/** the source of a link read again: a document's bytes or a picture's, or why it could not be read */
export type LinkSourceResult =
  | { ok: true; kind: 'document'; name: string; dataUrl: string }
  | {
      ok: true
      kind: 'picture'
      name: string
      base64: string
      mime: LinkPictureMime
    }
  | { ok: false; reason: 'missing' | 'tooLarge' | 'unsupported' | 'password' | 'failed' }

/** result of an openDocxDecrypt attempt; wrong-password keeps the prompt open */
export type DecryptOpenResult =
  | { ok: true; result: OpenFileResult }
  | { ok: false; reason: 'wrong-password' | 'unsupported' | 'error'; error?: string }

export interface PickImageResult {
  /** raw image bytes, base64 encoded */
  base64: string
  mime: 'image/png' | 'image/jpeg' | 'image/gif'
  name: string
  /** where the file is, and that place as a file: URL (what a linked picture names) */
  path: string
  url: string
}

// ---- mail merge (genoffice#2097) ----

/** the answer to File > Rename… / Move…: the file's new path, or why it stayed where it was */
export type DocMoveResult =
  { ok: true; path: string } | { ok: false; error: 'missing' | 'badName' | 'exists' | 'failed' }

/** the open document's file as the file system has it */
export interface DocFileInfo {
  path: string
  sizeBytes: number
  createdMs: number
  modifiedMs: number
}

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
import type { HeadlessExportTarget } from '@genoffice/electron-utils/headless-export'
import type { FaceVerticalMetrics } from '@genoffice/font-metrics'
import type { AiPanelPrefs } from '@genoffice/ui'
import type { SaveAsExportFormat } from './save-as-format'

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
export { AI_PROVIDERS } from '@genoffice/ai-provider/browser'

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
export type MenuCommand = ActionCommandId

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
  /** the created file, when it is written directly (pdf/md); docx opens as a new tab that saves itself */
  path?: string
  error?: string
}

/** AI-authored content queued for a docs tab spawned by create_document */
export interface AiDocContent {
  title: string
  html: string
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

/** a regular item of the Zotero library, as Quick Cite and the library pane list it */
export interface ZoteroLocalItem {
  key: string
  /** the user library's id: the item's URI is http://zotero.org/users/<id>/items/<key> */
  libraryId: number
  title: string
  /** Zotero's own creator summary ("Smith", "Smith and Lee", "Smith et al.") */
  creators: string
  year: string
  itemType: string
}

export interface ZoteroLocalCollection {
  key: string
  name: string
  parent: string | null
}

/** one item's CSL-JSON and its citation formatted by Zotero in the requested style */
export interface ZoteroLocalCiteData {
  key: string
  libraryId: number
  itemData: Record<string, unknown>
  citation: string
}

/** off: the local API setting is disabled; unreachable: Zotero is not running */
/** items per page of a local API listing (the Web API's own maximum) */
export const ZOTERO_LOCAL_PAGE = 100

/** a page of a listing, with how many items the whole listing holds */
export interface ZoteroLocalItemPage {
  items: ZoteroLocalItem[]
  total: number
}

export type ZoteroLocalErrorCode = 'off' | 'unreachable' | 'bad-response' | 'bad-request'

export type ZoteroLocalResult<T> =
  { ok: true; value: T } | { ok: false; errorCode: ZoteroLocalErrorCode; error: string }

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
 * `read_document` / `read_blocks` reuse the built-in agent's tool executors;
 * `save_document` writes the live document to an explicit path.
 */
export type McpEditorCommand =
  | 'insert_content'
  | 'replace_blocks'
  | 'apply_ops'
  | 'insert_picture'
  | 'insert_picture_at_selection'
  | 'read_document'
  | 'read_blocks'
  | 'save_document'

export interface McpCommandMessage {
  requestId: string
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
  passwordIntentPending?: boolean
  dataUrl?: string
}

/** One saved version of a document in the git-backed history (see docs/document-versioning.md) */
export interface DocVersionInfo {
  /** Full commit oid (SHA-1 hex) */
  oid: string
  /** Short oid for display */
  shortOid: string
  /** What produced the save: manual, autosave, ai, convert, restore or base */
  source: 'manual' | 'autosave' | 'ai' | 'convert' | 'restore' | 'base'
  /** Commit message (user-provided or source name) */
  message?: string
  /** UTC ISO timestamp */
  ts: string
  /** Document size at this version, in bytes */
  sizeBytes: number
  /** When set, this version was also mirrored into an external git repository */
  externalGit?: {
    /** repository root path */
    repoRoot: string
    /** branch the mirror commits to */
    branch: string
  }
}

/** A single line in a version diff hunk. */
export interface VersionDiffLine {
  /** 'same' = unchanged, 'add' = only in the new version, 'del' = only in the old */
  kind: 'same' | 'add' | 'del'
  /** the line's text (without the leading marker) */
  text: string
  /** 1-based line number in the old version, or null for added lines */
  oldLine: number | null
  /** 1-based line number in the new version, or null for deleted lines */
  newLine: number | null
  /** word-level segments for changed lines (null for unchanged) */
  words?: Array<{ kind: 'same' | 'add' | 'del'; text: string }>
}

/** A hunk: a run of context lines around a cluster of changes. */
export interface VersionDiffHunk {
  oldStart: number
  oldLines: number
  newStart: number
  newLines: number
  lines: VersionDiffLine[]
}

/** The full diff of two document versions. */
export interface VersionDiff {
  /** raw content differs although extracted text is identical */
  contentChanged?: boolean
  /** true when the two versions are identical */
  equal: boolean
  /** hunks with surrounding context; empty when equal */
  hunks: VersionDiffHunk[]
  /** total added lines */
  addedCount: number
  /** total removed lines */
  removedCount: number
  /** true when the inputs were too large to diff line-by-line */
  truncated?: boolean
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

export interface DesktopApi {
  /** current UI language (persisted by the shell in app-settings.json) */
  getLanguage(): Promise<'zh' | 'en' | 'ja' | 'ko' | 'fr' | 'de' | 'es' | 'th' | 'id' | 'ru' | 'ar'>
  /** OS regional-settings locale (BCP 47); Word derives the new-document paper size from it */
  getSystemLocale(): Promise<string>
  /** language switched from the shell home page */
  onLanguageChanged(
    handler: (
      lang: 'zh' | 'en' | 'ja' | 'ko' | 'fr' | 'de' | 'es' | 'th' | 'id' | 'ru' | 'ar',
    ) => void,
  ): () => void
  /** current UI theme preference (persisted by the shell in app-settings.json) */
  getTheme(): Promise<UiTheme>
  /** theme switched from the shell home page */
  onThemeChanged(handler: (theme: UiTheme) => void): () => void
  /** current document page theme preference (genoffice#1811, persisted by the shell in app-settings.json) */
  getDocumentTheme(): Promise<DocTheme>
  /** document page theme switched from the shell home page */
  onDocumentThemeChanged(handler: (theme: DocTheme) => void): () => void
  /** app-wide measurement unit (Settings ▸ General); the raw shell answer, validated by units.ts */
  getMeasurementUnit?(): Promise<unknown>
  /** pick the app-wide unit (null = follow the UI language) */
  setMeasurementUnit?(
    unit: import('@genoffice/ui/measurement').MeasurementUnit | null,
  ): Promise<unknown>
  onMeasurementUnitChanged?(handler: (state: unknown) => void): () => void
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
  /** Zotero is installed or running on this machine: the Zotero ribbon tab shows */
  zoteroAvailable(): Promise<boolean>
  /** invoke Zotero's word-processor integration and service its document callbacks */
  zoteroCommand(command: ZoteroCommand): Promise<ZoteroCommandResult>
  onZoteroRequest(handler: (request: ZoteroRendererRequest) => void): () => void
  /** Zotero's local API (read-only, 127.0.0.1): Quick Cite and the library pane */
  zoteroSearch(query: string): Promise<ZoteroLocalResult<ZoteroLocalItem[]>>
  zoteroCollections(): Promise<ZoteroLocalResult<ZoteroLocalCollection[]>>
  /** one page of a collection's items (the whole library for null), from `start` */
  zoteroCollectionItems(
    collectionKey: string | null,
    query: string,
    start?: number,
  ): Promise<ZoteroLocalResult<ZoteroLocalItemPage>>
  zoteroCiteData(keys: string[], style: string): Promise<ZoteroLocalResult<ZoteroLocalCiteData[]>>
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
  /** returns true when this tab was created via "New Document" and should start blank */
  consumeNewBlankDoc(): Promise<boolean>
  /** AI-authored content queued for this tab by create_document; one-shot, null when none */
  consumeAiDocContent(): Promise<AiDocContent | null>
  /** Headless export mode: the path and format this hidden renderer must export, null in normal use */
  consumeHeadlessExport(): Promise<HeadlessExportTarget | null>
  /** Headless export mode: report the export outcome so the main process can quit */
  headlessExportDone(result: { ok: boolean; error?: string }): void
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
    /** commit message for the version history line of this save */
    message?: string,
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
  /** tab closed but webContents kept alive (shell freeze workaround) — stop background timers */
  onTeardown(handler: () => void): () => void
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
  /** Reset Ignored Words: the words this window set aside with Ignore All are checked again */
  spellResetIgnored(): Promise<void>
  /** Blink-side replacement of the misspelled word under the last right-click */
  spellReplace(word: string): Promise<void>
  /** the built-in checker's verdict on one word, in the languages being checked */
  spellIsMisspelled(word: string): boolean
  /** only where a lookup leaves the page (Windows): the verdicts on many words in one go */
  spellAreMisspelled?(words: string[]): boolean[]
  spellSuggestions(word: string): string[]
  spellLanguages(): Promise<SpellLanguages>
  /** a dictionary finished loading: words looked up before it are to be looked up again */
  onSpellDictionaryReady?(handler: () => void): () => void
  spellSetLanguages(langs: string[]): Promise<SpellLanguages>
  /** writes template bytes to a .dotx the user picks; the open document is not affected */
  saveTemplate(
    defaultName: string,
    data: ArrayBuffer,
    preview?: TemplatePreviewRect,
    /** the gallery picture as a JPEG, when the first page is not whole on screen */
    thumbnail?: ArrayBuffer,
  ): Promise<{ ok: boolean; path?: string; error?: string }>
  /** a template to start a new document from: the named one of the templates folder, or one the user picks */
  openTemplate(fromGallery?: string): Promise<OpenDocxResult>
  /** the protected template openTemplate just reported, opened with its password */
  openTemplateDecrypt(password: string): Promise<DecryptOpenResult>
  /** the templates folder's templates */
  listTemplates(): Promise<TemplateEntry[]>
  /** the themes folder's theme files */
  listThemes(): Promise<SavedThemeEntry[]>
  /** asks where to keep `themeXml` as an Office theme file (the themes folder by default) and writes it */
  saveTheme(defaultName: string, themeXml: string): Promise<SaveThemeResult>
  /** removes a theme file of the themes folder */
  deleteTheme(name: string): Promise<boolean>
  /** asks for a theme file, a document or a template and reads its theme part */
  pickTheme(): Promise<PickThemeResult>
  /** sourcePath: the document's current path — Save As uses its desired next-save
   *  password and commits that state to the chosen path only after success */
  saveDocxAs(
    defaultName: string,
    data: ArrayBuffer,
    sourcePath?: string | null,
    /** commit message for the version history line of this save */
    message?: string,
  ): Promise<{
    ok: boolean
    path?: string
    error?: string
    /** the dialog picked another format: nothing was written, export to `path` instead */
    exportAs?: SaveAsExportFormat
    passwordIntentPending?: boolean
    dataUrl?: string
  }>
  /** first save of a new document: silently writes into the default folder, no dialog */
  saveDocxNew(
    defaultName: string,
    data: ArrayBuffer,
    /** commit message for the version history line of this save */
    message?: string,
  ): Promise<{
    ok: boolean
    path?: string
    error?: string
    passwordIntentPending?: boolean
    dataUrl?: string
  }>
  /** MCP-driven output: write the current document to an explicit absolute path
   *  with no dialog; refuses to replace an existing file unless overwrite is true */
  saveDocxTo(path: string, data: ArrayBuffer, overwrite: boolean): Promise<McpSaveResult>
  /** Git-backed version history of the open document (docs/document-versioning.md) */
  listDocVersions(path: string): Promise<DocVersionInfo[]>
  /** Exact bytes of one version, base64; null when the version is gone */
  readDocVersion(path: string, oid: string): Promise<string | null>
  /** Open one version as the current document; the disk file is untouched until the next save */
  openDocVersion(path: string, oid: string): Promise<{ ok: boolean; result?: OpenDocxResult }>
  /** Unified diff between two versions (extracted text) */
  diffDocVersions(path: string, oidA: string, oidB: string): Promise<VersionDiff | null>
  /** Unified diff of the live editor buffer against the branch HEAD */
  diffDocVersionsBuffer(path: string, data: ArrayBuffer): Promise<VersionDiff | null>
  /** Manual commit: snapshot the editor buffer (data) or disk bytes as a new version */
  commitDocVersion(
    path: string,
    message?: string,
    data?: ArrayBuffer,
    source?: 'commit' | 'manual',
  ): Promise<{ ok: boolean; oid?: string; error?: string }>
  /** Status: compare disk bytes against HEAD; added/removed are line stats of the difference */
  getVersionsStatus(path: string): Promise<{
    ok: boolean
    hasHead?: boolean
    changed?: boolean
    headOid?: string
    headShortOid?: string
    headMessage?: string
    headTs?: string
    added?: number
    removed?: number
    error?: string
  }>
  /** Whether external-git mirroring is enabled (default: off) */
  getVersionsMirrorEnabled(): Promise<boolean>
  /** Enable or disable external-git mirroring */
  setVersionsMirrorEnabled(enabled: boolean): Promise<boolean>
  /** Open the shell versions drawer for this document — the ONE versions
   *  panel of the suite (2026-12-24 unification; the docs pane is gone) */
  versionsToggleFor(path: string): Promise<unknown>
  /** Buffer bridge: the shell main asks this view for the live editor buffer;
   *  answer with versionsBufferReply (bytes + dirty flag) */
  onVersionsBufferRequest(
    handler: (reqId: string, purpose: 'stats' | 'diff' | 'commit') => void,
  ): () => void
  versionsBufferReply(
    reqId: string,
    bytes: Uint8Array | null,
    text: string | null,
    dirty: boolean,
    error?: string,
    stats?: { added?: number; removed?: number; equal?: boolean },
  ): void
  /** The shell versions drawer asks this view to load a version's bytes into
   *  the editor (docx restore semantics: disk untouched until the next save) */
  onVersionsRestoreDocx(
    handler: (req: { reqId: string; path: string; oid: string }) => void,
  ): () => void
  versionsRestoreDocxReply(reqId: string, ok: boolean, error?: string): void
  /** The shell versions drawer asks this view to run the docx commit on the
   *  live buffer; answer with versionsCommitDocxReply */
  onVersionsCommitDocx(
    handler: (req: { reqId: string; path: string; message: string }) => void,
  ): () => void
  versionsCommitDocxReply(reqId: string, ok: boolean, error?: string): void
  /** MCP bridge: receive an editor command pushed by the shell main process */
  onMcpCommand(handler: (message: McpCommandMessage) => void): () => void
  /** MCP bridge: report a command's outcome back to the shell main process */
  reportMcpResult(result: McpCommandResult): void
  /** MCP bridge: announce that this tab's editor is ready for commands */
  signalMcpReady(): void
  /** tell the shell this view has painted its first frame (issue #3457) */
  signalTabReady?(): void
  getRecentFiles(): Promise<string[]>
  pickImage(): Promise<PickImageResult | null>
  pickDocx(): Promise<PickDocxResult>
  /** `pictures` offers the formats a linked picture can be read from */
  pickLinkFile(pictures?: boolean): Promise<PickLinkFileResult>
  /** Edit > Links: read the file a link names (a path or file: URL as the document states it) */
  readLinkSource(source: string, kind: 'document' | 'picture'): Promise<LinkSourceResult>
  /** Edit > Links > Open Source: false when there is no such local file */
  openLinkSource(source: string): Promise<boolean>
  /** a copy was made here: its range can be linked to under this token until the next copy (null withdraws it) */
  offerLinkSource(token: string | null): void
  /**
   * Paste link: whether the copy with this token can still be linked to; with `commit` the
   * document it was made in bookmarks the range and the bookmark's name comes back
   */
  claimLinkSource(token: string, commit: boolean): Promise<LinkSourceClaim>
  /** another document asks for the range copied under `token` to be bookmarked */
  onLinkSourceMark(handler: (token: string) => void): () => void
  /** the answer: the bookmark's name, or null when the range is gone */
  linkSourceMarked(token: string, bookmark: string | null): void
  organizerOpen(): Promise<OrganizerFileResult>
  organizerSave(path: string, data: ArrayBuffer): Promise<{ ok: boolean; error?: string }>
  /** show a document made here (a comparison result) in a new tab, untitled and unsaved */
  openResultTab(data: Uint8Array): Promise<void>
  /** File > Rename…: the open document's file takes this name in its own folder */
  renameDoc(name: string): Promise<DocMoveResult>
  /** File > Move…: asks for a folder and moves the open document's file there; null when canceled */
  moveDoc(): Promise<DocMoveResult | null>
  /** File > Properties, General: the open document's file as it is on disk; null for one never saved */
  fileInfo(): Promise<DocFileInfo | null>
  /** Mailings tab: pick a local .xlsx or .csv and read it as a recipient list */
  pickMergeDataSource(): Promise<MergeDataSourceResponse>
  /** Mailings tab: write the merged documents (one file, or one per record) */
  writeMergeOutput(request: MergeOutputRequest): Promise<MergeOutputResponse>
  /** vertical metrics of an installed family (exact name match), null when missing */
  fontMetrics(family: string): Promise<FaceVerticalMetrics | null>
  /** the other spellings of the installed faces behind these names: a localized
   *  (CJK) family name yields the English spelling the browser resolves.
   *  Only the names that have an alias are answered (genoffice#2449). */
  fontAliases(names: readonly string[]): Promise<Record<string, readonly string[]>>
  getAiSettings(): Promise<AiSettings>
  setAiSettings(settings: AiSettings): Promise<void>
  /** ai-settings.json was rewritten by any renderer; re-read it */
  onAiSettingsChanged(handler: () => void): () => void
  /** shell only: switch to Home and open Settings › AI Model (rejects in standalone) */
  openAiModelSettings(): Promise<void>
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
  /** Collect the style and layout garbage print jobs leave in this renderer */
  collectPrintGarbage(): Promise<void>
  /** What the window shows now, as a JPEG data URL; null when it cannot be taken. */
  captureWindow(): Promise<string | null>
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
  pickExportImagesTarget(): Promise<{ dir: string; pdfPath: string } | null>
  /** Read back and delete the temp PDF written for an image export */
  takeExportPdf(pdfPath: string): Promise<{ ok: boolean; base64?: string; error?: string }>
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
  aiChat(request: AiChatRequest): Promise<AiChatResponse>
  /** start a streaming AI call; deltas arrive via onAiStream with the same requestId */
  aiStream(request: AiStreamRequest): Promise<void>
  aiStreamCancel(requestId: string): Promise<void>
  /** Genspark account status (gsk login state); withEmail also returns the email (needs a network request, slower) */
  aiGskStatus(withEmail?: boolean): Promise<GenSparkAccountStatus>
  /** Open the browser to log in to Genspark (fire-and-forget; aiGskStatus flips to logged-in when done) */
  aiGskLogin(): Promise<void>
  /** A browser-approved Genspark login landed (whichever surface started it) */
  onGskLoginLanded(handler: () => void): () => void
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
  fetchImage(url: string): Promise<{ base64: string; mime: string } | null>
  /** AI image generation via the Genspark cloud channel (requires login + cloud tools) */
  aiGenerateImage(op: {
    prompt: string
    aspectRatio?: string
  }): Promise<{ url?: string; error?: string }>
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
  openSourcePath(path: string, opts?: { page?: number }): Promise<void>
  /** all open docs tabs, for View → Switch Tab */
  listDocsTabs(): Promise<DocsTabInfo[]>
  arrangeAllWindows(): Promise<void>
  /** detached Docs windows return to the tab strip */
  gatherWindows(): Promise<void>
  /** how many Docs windows stand outside the tab strip, now and whenever it changes */
  detachedWindowCount?(): Promise<number>
  onDetachedWindowsChanged?(handler: (count: number) => void): () => void
  focusDocsTab(id: string): Promise<void>
  /** subscribe to AI stream chunks; returns unsubscribe */
  onAiStream(handler: (chunk: AiStreamChunk) => void): () => void
  /** subscribe to native menu commands; returns unsubscribe */
  onMenuCommand(handler: (command: MenuCommand, payload?: string) => void): () => void
  /** the menu is about to run a paste-and-match-style paste: the next paste
   *  event must insert the clipboard text literally (no Markdown parsing);
   *  returns unsubscribe */
  onPastePlain(handler: () => void): () => void
  /** Close guard: main process queries pre-close state (dirty flag + autosave switch; if autosave is on, save silently without a dialog) */
  onCloseCheck(handler: () => void): () => void
  reportCloseCheck(state: { dirty: boolean; autoSave: boolean; filePath?: string | null }): void
  /** Close guard chose "Save": main process asks the renderer to run the full save flow */
  onCloseSaveRequest(handler: () => void): () => void
  reportCloseSaveResult(ok: boolean): void
  /** Close guard chose "Save to history": main process asks the renderer for the live buffer bytes to commit as a version */
  onCloseHistoryRequest(handler: () => void): () => void
  reportCloseHistoryResult(ok: boolean): void
  /** keep the native menu's check marks and enabled state in sync with renderer state */
  reportCommandState(state: CommandMenuState): void
  /** the menu bar's commands with their labels, for the Customize Keyboard dialog */
  keyCatalog(): Promise<{ id: string; label: string; menu: string; path: string }[]>
  /** the user's keyboard assignments, kept per machine */
  getKeyOverrides(): Promise<KeyOverrides>
  setKeyOverrides(overrides: KeyOverrides): Promise<KeyOverrides>
  onKeyOverridesChanged(handler: (overrides: KeyOverrides) => void): () => void
  /** the keys in force while the open document carries its own, for the menu bar; null when it has none */
  setDocumentKeyOverrides?(overrides: KeyOverrides | null): void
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
/** the longest display payload a copied picture hands the clipboard bridge (a drawing's XML rides in it) */
export const MAX_COPY_IMAGE_META_CHARS = 256 * 1024

export const VIEW_IMAGE_CHANNEL = 'genoffice:view-image'
