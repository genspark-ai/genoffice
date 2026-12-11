import type { AiSettings, AiStreamChunk, AiStreamRequest } from '@genoffice/ai-provider'
import type { AiPanelPrefs, AiPanelSide } from '@genoffice/ui/ai-panel-prefs'
import type { DrawDoc } from './doc'

export type Theme = 'light' | 'dark' | 'system'

export interface Snapshot {
  doc: DrawDoc
  path?: string
  language: string
  theme: Theme
  aiModelSettings?: boolean
}

export type ImportFormat = 'drawio' | 'excalidraw'

export interface ImportedFile {
  format: ImportFormat
  content: string
  name: string
}

export interface DrawApi {
  ai: DrawAiApi
  load(): Promise<Snapshot>
  update(doc: DrawDoc): void
  save(asCopy?: boolean): Promise<boolean>
  onSaved(listener: () => void): () => void
  onSaveRequested(listener: (asCopy: boolean) => void): () => void
  onTheme(listener: (theme: Theme) => void): () => void
  importFile(): Promise<ImportedFile | null>
  exportFile(format: 'drawio' | 'excalidraw', content: string, name: string): Promise<boolean>
}

export const DRAW_CHANNELS = {
  load: 'draw:load',
  update: 'draw:update',
  save: 'draw:save',
  saved: 'draw:saved',
  requestSave: 'draw:request-save',
  theme: 'app:theme-changed',
  importFile: 'draw:import',
  exportFile: 'draw:export',
} as const

export interface DrawAiApi {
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
