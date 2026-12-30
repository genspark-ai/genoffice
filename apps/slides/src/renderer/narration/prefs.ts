/** The choices of the Narrate tab; the Generate dialog and the video export start from them. */
import { NARRATION_OWN_VOICE, voiceSpeed } from '@genoffice/pptx-engine/narration-text'
import type { VideoMusic } from '../video-export/music'
import type { NarrationPointer } from '../video-export/narration-overlay'

export interface NarrationPrefs {
  /** '' is the voice service's own */
  voice: string
  speed: number
  pointer: NarrationPointer
  subtitles: boolean
  music: VideoMusic
}

export const POINTERS = [
  ['cursor', 'narrPointerCursor'],
  ['box', 'narrPointerBox'],
  ['spotlight', 'narrPointerSpotlight'],
  ['none', 'narrPointerNone'],
] as const satisfies readonly (readonly [NarrationPointer, string])[]

export const MUSIC = [
  ['none', 'narrMusicNone'],
  ['soft', 'narrMusicSoft'],
  ['bright', 'narrMusicBright'],
] as const satisfies readonly (readonly [VideoMusic, string])[]

export const NARRATION_SPEEDS = [0.8, 0.9, 1, 1.1, 1.25, 1.5] as const
const OWN_VOICE_SPEEDS = [0.8, 0.9, 1, 1.1, 1.2] as const

/** The speeds `voice` can be asked for. */
export const narrationSpeeds = (voice: string): readonly number[] =>
  voice === NARRATION_OWN_VOICE ? OWN_VOICE_SPEEDS : NARRATION_SPEEDS
export const NARRATION_MAX_MINUTES = 120

const KEY = 'ai-slides-narration-prefs'

const DEFAULTS: NarrationPrefs = {
  voice: '',
  speed: 1,
  pointer: 'cursor',
  subtitles: true,
  music: 'none',
}

export function loadNarrationPrefs(): NarrationPrefs {
  try {
    const saved = JSON.parse(localStorage.getItem(KEY) ?? '{}') as Partial<NarrationPrefs>
    const speed = Number(saved.speed)
    const voice = typeof saved.voice === 'string' ? saved.voice : DEFAULTS.voice
    return {
      voice,
      speed: voiceSpeed(voice, speed >= 0.5 && speed <= 2 ? speed : DEFAULTS.speed),
      pointer:
        saved.pointer === 'box' || saved.pointer === 'spotlight' || saved.pointer === 'none'
          ? saved.pointer
          : 'cursor',
      subtitles: saved.subtitles !== false,
      music: saved.music === 'soft' || saved.music === 'bright' ? saved.music : 'none',
    }
  } catch {
    return DEFAULTS
  }
}

export function saveNarrationPrefs(prefs: NarrationPrefs): void {
  try {
    localStorage.setItem(KEY, JSON.stringify(prefs))
  } catch {
    // private mode: the choices last for the session
  }
}

/** m:ss */
export function clock(ms: number): string {
  const s = Math.max(0, Math.round(ms / 1000))
  return `${Math.floor(s / 60)}:${String(s % 60).padStart(2, '0')}`
}
