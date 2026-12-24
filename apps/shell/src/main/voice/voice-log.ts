import { appendFileSync, renameSync, statSync } from 'node:fs'
import type { VoiceSpeechPause, VoiceSpeechReport } from '../../shared/voice-api'
import { typesText } from './voice-guard'

export interface VoiceLogAction {
  tool: string
  ok: boolean
  summary: string
  ms: number
}

export type VoiceLogEntry =
  | {
      kind: 'command'
      said: string
      reply: string
      did: string[]
      actions: VoiceLogAction[]
      ms: number
      /** ms after the speaker stopped (after it was sent, when typed): the text, the first action, the reply */
      timing?: { text: number; firstAction?: number; reply?: number }
      /** requests the model answered, and the ms spent waiting for them */
      model?: { rounds: number; ms: number }
      /** run without the model */
      quick?: true
      error?: string
    }
  | { kind: 'panel'; request: string; outcome: string }
  /** said while a command ran and not a stop word: whether it was taken for a stop */
  | { kind: 'stop'; command: string; said: string; stop: boolean; ms: number }
  /** an action put to the user before it was taken: by a button, by voice, or left unanswered */
  | {
      kind: 'confirm'
      ask: string
      answer: 'yes' | 'no' | 'timeout' | 'other' | 'stopped'
      by?: 'button' | 'said'
      ms: number
    }
  /** how a spoken reply played: stopped for somebody talking, or left waiting for its audio */
  | ({ kind: 'speech' } & VoiceSpeechReport)

const TYPES_TEXT = new Set(['type_in_control', 'click_point', 'type_text'])

/** A step as the log keeps it: of text typed into a field only how long it was, which may be a password or a card number. */
export function loggedCall(tool: string, args: Record<string, unknown>): string {
  const kept =
    TYPES_TEXT.has(tool) && typeof args.text === 'string' && args.text
      ? { ...args, text: `[${[...args.text].length} chars]` }
      : // a password can be spelled out one key at a time
        tool === 'press_keys' && typeof args.keys === 'string' && typesText(args.keys)
        ? { ...args, keys: '[key]' }
        : args
  return `${tool} ${JSON.stringify(kept).slice(0, 300)}`
}

const LIMIT_BYTES = 1 << 20

/** One line per command in the user's own data folder: what was heard, what ran, what was said. */
export function appendVoiceLog(path: string, entry: VoiceLogEntry, now = new Date()): void {
  try {
    try {
      if (statSync(path).size > LIMIT_BYTES) renameSync(path, `${path}.1`)
    } catch {
      /* no log yet */
    }
    appendFileSync(path, `${JSON.stringify({ ts: now.toISOString(), ...entry })}\n`, {
      mode: 0o600,
    })
  } catch {
    /* a log that cannot be written must not fail the command */
  }
}

const MAX_PAUSES = 20
const count = (value: unknown): number =>
  typeof value === 'number' && Number.isFinite(value) ? Math.max(0, Math.round(value)) : 0

/** What the voice window reported, kept to what the log has a place for. */
export function speechLogEntry(raw: unknown): VoiceLogEntry | null {
  if (!raw || typeof raw !== 'object') return null
  const report = raw as Record<string, unknown>
  const pauses: VoiceSpeechPause[] = (Array.isArray(report.pauses) ? report.pauses : [])
    .slice(0, MAX_PAUSES)
    .filter(
      (pause): pause is Record<string, unknown> => Boolean(pause) && typeof pause === 'object',
    )
    .map((pause) => ({
      atMs: count(pause.atMs),
      by: pause.by === 'recognizing' ? 'recognizing' : 'speaking',
      ...(typeof pause.score === 'number' ? { score: Math.round(pause.score * 100) / 100 } : {}),
      level: typeof pause.level === 'number' ? Math.round(pause.level * 10000) / 10000 : 0,
      ...(typeof pause.forMs === 'number' ? { forMs: count(pause.forMs) } : {}),
    }))
  return {
    kind: 'speech',
    chars: count(report.chars),
    detector: report.detector === 'model' ? 'model' : 'level',
    ...(report.format === 'pcm' || report.format === 'mp3' || report.format === 'file'
      ? { format: report.format }
      : {}),
    ...(typeof report.firstAudioMs === 'number'
      ? { firstAudioMs: count(report.firstAudioMs) }
      : {}),
    audioMs: count(report.audioMs),
    gaps: count(report.gaps),
    gapMs: count(report.gapMs),
    pauses,
    ended: report.ended === 'played' || report.ended === 'dropped' ? report.ended : 'no-audio',
  }
}
