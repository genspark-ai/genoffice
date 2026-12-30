import type { AiSettings, AiStreamChunk, AiStreamRequest } from '@genoffice/ai-provider'
import type { Lang } from '@genoffice/i18n'
import type { AiPanelPrefs, AiPanelSide } from '@genoffice/ui/ai-panel-prefs'
import type { Board, Shape } from './board'
import type { ExternalOpsRequest, ExternalOpsResult } from './external-ops'
import type { PdfSheet } from './pdf-page'
import type { VisioNote } from './visio'

export type Theme = 'light' | 'dark' | 'system'
// the shell's document page theme: what a board's surface does, 'follow' being the UI theme
export type DocTheme = 'follow' | 'light' | 'dark'
export type InsertTarget = 'docs' | 'slides'
/** The app-wide auto save setting; `updatedAt` is 0 until it has ever been set. */
export interface AutoSaveDefault {
  on: boolean
  updatedAt: number
}
/** A picture of a Visio drawing that only the editor can draw: an EMF or WMF, at this size in px. */
export interface MetafilePicture {
  key: string
  mime: string
  bytes: Uint8Array
  width: number
  height: number
}
export interface Snapshot {
  board: Board
  dirty: boolean
  path?: string
  // what a Visio import simplified, reported once
  importNotes?: VisioNote[]
  // pictures of the Visio drawing still to be drawn; the board has an empty box for each
  metafiles?: MetafilePicture[]
  language: Lang
  theme: Theme
  aiModelSettings?: boolean
  insertTargets?: boolean
  // the assistant can have a picture generated
  aiPictures?: boolean
  // objects copied on some board are waiting to be pasted
  copied?: boolean
}
/** Objects copied on a board: `picked` are the ids that were selected, `own` that it was this board. */
export interface CopiedObjects {
  shapes: Shape[]
  picked: string[]
  own: boolean
}
export interface WhiteboardApi {
  ai: WhiteboardAiApi
  load(): Promise<Snapshot>
  // the metafiles of a load as PNGs, for the board and notes with those pictures in place
  drawnPictures(
    pictures: { key: string; dataUrl: string }[],
  ): Promise<Partial<Pick<Snapshot, 'board' | 'importNotes'>>>
  update(board: Board, revision: number): void
  // the page on screen, which is the one a reader or a change from outside the editor gets
  showPage(id: string): void
  save(asCopy?: boolean): Promise<boolean>
  /** open/refresh the shell versions drawer for the active tab's document
   *  (rail entry, 2026-12-24); the shell authorizes by active tab */
  versionsToggle(): Promise<unknown>
  // to the board's own file, without a word; false only when it could not be written
  autoSave(): Promise<boolean>
  getAutoSaveDefault(): Promise<AutoSaveDefault>
  onAutoSaveDefaultChanged(listener: (value: AutoSaveDefault) => void): () => void
  /** one sheet for each picture */
  exportPdf(sheets: PdfSheet[]): Promise<Uint8Array<ArrayBuffer>>
  // the board as the main process last received it, as a Visio drawing
  // `only` keeps the drawing to those objects
  exportVisio(only?: string[]): Promise<Uint8Array<ArrayBuffer>>
  insertPicture(target: InsertTarget, dataUrl: string, width: number, height: number): Promise<void>
  // an image generated from a description, as the `src` of a board picture
  generatePicture(prompt: string, aspect?: string): Promise<{ dataUrl?: string; error?: string }>
  // a PNG onto the system clipboard
  copyPicture(dataUrl: string, width: number, height: number): Promise<void>
  // in the system's browser or mail program; only an address an object on the board carries
  openLink(link: string): void
  // kept by the app, so another board can paste them
  copyObjects(shapes: Shape[], picked: string[]): void
  copiedObjects(): Promise<CopiedObjects | undefined>
  onCopied(listener: () => void): () => void
  // the app did not keep the change just made: the board is outside what one can hold
  onRefused(listener: () => void): () => void
  onSaved(listener: (revision: number) => void): () => void
  // the board's file, each time it gets one or another: after a save, and when it is renamed
  onPath(listener: (path: string) => void): () => void
  // a press on the shell's tab strip, which this page never sees: open menus close on it
  onChromePressed(handler: () => void): () => void
  onSaveRequested(listener: (asCopy: boolean) => void): () => void
  // operations from outside the editor (an MCP client); the answer goes back with the request id
  onApplyOps(listener: (request: ExternalOpsRequest) => void): () => void
  opsApplied(id: string, result: ExternalOpsResult): void
  onTheme(listener: (theme: Theme) => void): () => void
  getDocumentTheme(): Promise<DocTheme>
  onDocumentTheme(listener: (theme: DocTheme) => void): () => void
  onLanguage(listener: (lang: Lang) => void): () => void
}

export const WHITEBOARD_CHANNELS = {
  load: 'whiteboard:load',
  drawnPictures: 'whiteboard:drawn-pictures',
  update: 'whiteboard:update',
  showPage: 'whiteboard:show-page',
  save: 'whiteboard:save',
  autoSave: 'whiteboard:auto-save',
  versionsBuffer: 'whiteboard:versions-buffer',
  exportPdf: 'whiteboard:export-pdf',
  exportVisio: 'whiteboard:export-visio',
  insertPicture: 'whiteboard:insert-picture',
  copyPicture: 'whiteboard:copy-picture',
  generatePicture: 'whiteboard:generate-picture',
  openLink: 'whiteboard:open-link',
  copyObjects: 'whiteboard:copy-objects',
  copiedObjects: 'whiteboard:copied-objects',
  copied: 'whiteboard:copied',
  refused: 'whiteboard:refused',
  saved: 'whiteboard:saved',
  path: 'whiteboard:path',
  chromePressed: 'app:chrome-pressed',
  requestSave: 'whiteboard:request-save',
  applyOps: 'whiteboard:apply-ops',
  opsApplied: 'whiteboard:ops-applied',
  theme: 'app:theme-changed',
  getDocumentTheme: 'app:get-document-theme',
  documentTheme: 'app:document-theme-changed',
  language: 'app:language-changed',
  autoSaveDefault: 'app:get-auto-save-default',
  autoSaveDefaultChanged: 'app:auto-save-default-changed',
} as const

export interface WhiteboardAiApi {
  getSettings(): Promise<AiSettings>
  setSettings(value: AiSettings): Promise<void>
  getPanelPrefs(): Promise<AiPanelPrefs>
  setPanelSide(side: AiPanelSide): Promise<AiPanelPrefs>
  onPanelPrefsChanged(listener: (prefs: AiPanelPrefs) => void): () => void
  gskStatus(): Promise<{ loggedIn: boolean }>
  gskLogin(): Promise<void>
  openModelSettings(): Promise<void>
  stream(request: AiStreamRequest): Promise<void>
  cancel(requestId: string): Promise<void>
  onStream(listener: (chunk: AiStreamChunk) => void): () => void
  onSettingsChanged(listener: () => void): () => void
}

// The shell owns these channels for all editor views.
export const AI_CHANNELS = {
  settings: 'ai:get-settings',
  setSettings: 'ai:set-settings',
  panelPrefs: 'app:get-ai-panel-prefs',
  setPanelPrefs: 'app:set-ai-panel-prefs',
  panelPrefsChanged: 'app:ai-panel-prefs-changed',
  settingsChanged: 'ai:settings-changed',
  status: 'ai:gsk-status',
  login: 'ai:gsk-login',
  modelSettings: 'ai:open-model-settings',
  stream: 'ai:stream',
  chunk: 'ai:stream-chunk',
  cancel: 'ai:stream-cancel',
} as const
