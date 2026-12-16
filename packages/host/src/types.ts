/**
 * The host is everything an editor needs from the place it runs in: where
 * documents come from and go to, where preferences and recovery drafts live,
 * and who the user is. The editors never touch the file system, the network or
 * a storage API themselves; they ask the host. Three hosts exist:
 *
 * - `local`: a plain browser tab. Files come from the browser's file picker
 *   (File System Access API where the browser has it, an <input type=file>
 *   otherwise) and are saved back to the same file handle or downloaded.
 * - `foundry`: the editor runs as a Foundry Workshop widget; documents are
 *   Foundry objects and every save is a new version (see foundry.ts).
 * - `desktop`: the editor runs in the desktop app (apps/desktop); documents
 *   are files on the computer, opened and saved through the system's
 *   dialogs (see desktop.ts).
 *
 * No host makes a request to anything but its own origin.
 */

/** the three editors of the suite */
export type OfficeApp = 'docs' | 'sheets' | 'slides'

/** a document as the host hands it to an editor */
export interface HostDocument {
  /**
   * Stable id of the document in its host: a Foundry object primary key, or a
   * local id the local host made for a picked file. Editors treat it as an
   * opaque path-like string.
   */
  id: string
  /** file name with extension, e.g. "Budget.xlsx" */
  name: string
  bytes: Uint8Array
  /** the host's version label of these bytes, when it keeps versions */
  version?: string
  /** the host will refuse saves to this document (the editor offers Save As only) */
  readOnly?: boolean
}

export interface PickOptions {
  /** extensions with the dot, e.g. ['.docx', '.dotx'] */
  accept: readonly string[]
  /** shown in the picker's file-type list */
  description: string
}

export interface SaveRequest {
  /** the document being saved; null for a document no host file holds yet */
  id: string | null
  /** file name with extension */
  name: string
  bytes: Uint8Array
  mime: string
  /**
   * save: write over `id` (or create when it is null);
   * saveAs: always ask where (a new document);
   * auto: like save, but never prompts — a document with no id is skipped
   */
  mode: 'save' | 'saveAs' | 'auto'
}

export type SaveResult =
  | { ok: true; id: string; name: string; version?: string }
  | { ok: false; canceled?: boolean; error?: string }

export interface ExportRequest {
  name: string
  bytes: Uint8Array | Blob
  mime: string
}

/** small JSON preferences, per user */
export interface PrefStore {
  get<T>(key: string, fallback: T): T
  set<T>(key: string, value: T): void
  /** another tab (or the host) changed a key */
  subscribe(key: string, listener: (value: unknown) => void): () => void
}

/** crash-recovery copies of unsaved work, kept in the browser */
export interface DraftStore {
  put(key: string, draft: { name: string; bytes: Uint8Array }): Promise<void>
  get(key: string): Promise<{ name: string; bytes: Uint8Array; savedAt: number } | null>
  delete(key: string): Promise<void>
}

export interface OfficeHost {
  readonly kind: 'local' | 'foundry' | 'desktop'
  /** the document this page was opened for; null starts a blank document */
  initialDocument(app: OfficeApp): Promise<HostDocument | null>
  /** File ▸ Open */
  pickDocument(options: PickOptions): Promise<HostDocument | null>
  saveDocument(request: SaveRequest): Promise<SaveResult>
  /** PDF, images, CSV and other output that is not the document itself */
  exportFile(request: ExportRequest): Promise<SaveResult>
  /** the user's display name, for comment and revision authors */
  userName(): Promise<string>
  readonly prefs: PrefStore
  readonly drafts: DraftStore
}
