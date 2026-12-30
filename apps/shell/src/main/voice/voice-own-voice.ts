/**
 * A recording for the user's own voice, as it arrives from the Settings window.
 *
 * Electron-free.
 */

import {
  OWN_VOICE_MAX_SECONDS,
  OWN_VOICE_MIN_SECONDS,
  OWN_VOICE_SAMPLE_RATE,
} from '../../shared/voice-shell-api'
import { pcmToWav } from './voice-endpoints'

/** Mono PCM16 at OWN_VOICE_SAMPLE_RATE, or why it cannot be a sample. */
export function ownVoiceSampleFault(pcm: ArrayBuffer): 'short' | 'long' | null {
  const seconds = pcm.byteLength / 2 / OWN_VOICE_SAMPLE_RATE
  if (seconds < OWN_VOICE_MIN_SECONDS) return 'short'
  // a little over, for a recording cut at the limit
  return seconds > OWN_VOICE_MAX_SECONDS + 1 ? 'long' : null
}

export const ownVoiceWav = (pcm: ArrayBuffer): Uint8Array<ArrayBuffer> =>
  pcmToWav(new Uint8Array(pcm), OWN_VOICE_SAMPLE_RATE)
