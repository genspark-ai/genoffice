/**
 * What the shell window uses of the experimental voice control: the Settings
 * switch, the model settings under it, and the tab bar button. Kept apart from
 * voice-api.ts so the shell preload and the voice-window preload share no
 * module: a shared chunk would have to be `require`d, which a sandboxed
 * preload cannot do.
 */

export const VOICE_SHELL_CHANNELS = {
  getEnabled: 'voice:get-enabled',
  setEnabled: 'voice:set-enabled',
  showWindow: 'voice:show-window',
  enabledChanged: 'voice:enabled-changed',
  getWindowOpen: 'voice:get-window-open',
  windowOpenChanged: 'voice:window-open-changed',
  getModels: 'voice:get-models',
  setModels: 'voice:set-models',
  testModels: 'voice:test-models',
  getPrefs: 'voice:get-prefs',
  setPrefs: 'voice:set-prefs',
  prefsChanged: 'voice:prefs-changed',
} as const

/** an Electron accelerator: Cmd+Shift+Space on macOS, Ctrl+Shift+Space elsewhere */
export const VOICE_SUMMON_SHORTCUT = 'CommandOrControl+Shift+Space'

export type VoicePace = 'normal' | 'slow'

export interface VoicePrefs {
  /** an Electron accelerator that brings the voice window forward */
  shortcut: string
  /** slow: a pause before each action in another application, so it can be followed */
  pace: VoicePace
  /** what the user wants kept in mind for every command, in their own words */
  notes: string
}

export interface VoicePrefsState extends VoicePrefs {
  /** false when another application holds the shortcut */
  shortcutBound: boolean
}

export type VoiceModelBlock = 'asr' | 'tts' | 'fast'

/** an OpenAI-compatible endpoint the user filled in */
export interface VoiceEndpoint {
  baseUrl: string
  apiKey: string
  model: string
}

export type VoiceSpeechProvider = 'genspark' | 'custom'
/** `main`: the model chosen under AI Model */
export type VoiceFastProvider = 'genspark' | 'main' | 'custom'

/**
 * A provider left `null` follows the Genspark sign-in: Genspark when signed
 * in; signed out, the main model for `fast` and the custom endpoint for the
 * two speech blocks.
 */
export interface VoiceModelSettings {
  asr: { provider: VoiceSpeechProvider | null; custom: VoiceEndpoint }
  tts: { provider: VoiceSpeechProvider | null; custom: VoiceEndpoint & { voice: string } }
  fast: { provider: VoiceFastProvider | null; custom: VoiceEndpoint }
}

/** What the choices depend on outside the settings themselves. */
export interface VoiceModelAccount {
  signedIn: boolean
  /** the streaming recognizer's own sign-in, which can lapse while the key still works */
  speechSignedIn: boolean
  /** model id the main model resolves to now; '' when none is usable */
  mainModel: string
  /** the main model is Genspark's, and only the sign-in is missing */
  mainNeedsSignIn: boolean
}

export interface VoiceModelsState extends VoiceModelAccount {
  settings: VoiceModelSettings
}

export type VoiceModelTestResult = Record<
  VoiceModelBlock,
  { ok: boolean; ms: number; error?: string }
>

export interface VoiceShellApi {
  getEnabled(): Promise<boolean>
  setEnabled(on: boolean): Promise<boolean>
  /** open the voice window, or bring it to the front when it is already open */
  showWindow(): void
  onEnabledChanged(handler: (on: boolean) => void): () => void
  /** the voice window is up, so the microphone is in use */
  getWindowOpen(): Promise<boolean>
  onWindowOpenChanged(handler: (open: boolean) => void): () => void
  getModels(): Promise<VoiceModelsState>
  setModels(settings: VoiceModelSettings): Promise<VoiceModelsState>
  /** one small request per block with these settings, saved or not */
  testModels(settings: VoiceModelSettings): Promise<VoiceModelTestResult>
  getPrefs(): Promise<VoicePrefsState>
  /** only the fields given change: the rest stay as they are stored */
  setPrefs(
    change: Partial<VoicePrefs>,
    /** the notes an edit began from: when they are no longer the stored ones, the notes are left alone */
    notesFrom?: string,
  ): Promise<VoicePrefsState>
  /** also when a spoken command added to the notes */
  onPrefsChanged(handler: (state: VoicePrefsState) => void): () => void
}
