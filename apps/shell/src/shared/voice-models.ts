/**
 * Which service recognizes speech, speaks replies and runs the command loop.
 *
 * Electron-free: the stored settings and the sign-in state are passed in.
 */

import type {
  VoiceEndpoint,
  VoiceModelAccount,
  VoiceFastProvider,
  VoiceModelBlock,
  VoiceModelSettings,
  VoiceSpeechProvider,
} from './voice-shell-api'

const text = (value: unknown): string => (typeof value === 'string' ? value.trim() : '')

function endpoint(raw: unknown): VoiceEndpoint {
  const value = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>
  return {
    baseUrl: text(value.baseUrl).replace(/\/+$/, ''),
    apiKey: text(value.apiKey),
    model: text(value.model),
  }
}

function pick<T extends string>(raw: unknown, allowed: readonly T[]): T | null {
  return allowed.includes(raw as T) ? (raw as T) : null
}

const SPEECH: readonly VoiceSpeechProvider[] = ['genspark', 'custom']
const FAST: readonly VoiceFastProvider[] = ['genspark', 'main', 'custom']

/** Anything read from disk or sent over IPC, as settings with every field present. */
export function sanitizeVoiceModels(raw: unknown): VoiceModelSettings {
  const value = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>
  const block = (name: VoiceModelBlock) =>
    (value[name] && typeof value[name] === 'object' ? value[name] : {}) as Record<string, unknown>
  const tts = block('tts')
  return {
    asr: { provider: pick(block('asr').provider, SPEECH), custom: endpoint(block('asr').custom) },
    tts: {
      provider: pick(tts.provider, SPEECH),
      custom: {
        ...endpoint(tts.custom),
        voice: text((tts.custom as Record<string, unknown> | undefined)?.voice),
      },
    },
    fast: { provider: pick(block('fast').provider, FAST), custom: endpoint(block('fast').custom) },
  }
}

export interface VoiceModelChoice {
  asr: VoiceSpeechProvider
  tts: VoiceSpeechProvider
  fast: VoiceFastProvider
}

export function chosenVoiceModels(
  settings: VoiceModelSettings,
  signedIn: boolean,
): VoiceModelChoice {
  return {
    asr: settings.asr.provider ?? (signedIn ? 'genspark' : 'custom'),
    tts: settings.tts.provider ?? (signedIn ? 'genspark' : 'custom'),
    fast: settings.fast.provider ?? (signedIn ? 'genspark' : 'main'),
  }
}

export type VoiceModelGap = 'sign-in' | 'fields' | 'main-model'

/** Why each block cannot run as set; a block that can is absent. */
export function voiceModelGaps(
  settings: VoiceModelSettings,
  account: VoiceModelAccount,
): Partial<Record<VoiceModelBlock, VoiceModelGap>> {
  const choice = chosenVoiceModels(settings, account.signedIn)
  const gaps: Partial<Record<VoiceModelBlock, VoiceModelGap>> = {}
  for (const name of ['asr', 'tts', 'fast'] as const) {
    const provider = choice[name]
    const custom = settings[name].custom
    if (provider === 'genspark') {
      if (!(name === 'asr' ? account.speechSignedIn : account.signedIn)) gaps[name] = 'sign-in'
    } else if (provider === 'main') {
      if (account.mainNeedsSignIn) gaps[name] = 'sign-in'
      else if (!account.mainModel) gaps[name] = 'main-model'
    } else if (!custom.baseUrl || !custom.model) {
      // no key is a local server's normal state
      gaps[name] = 'fields'
    }
  }
  return gaps
}
