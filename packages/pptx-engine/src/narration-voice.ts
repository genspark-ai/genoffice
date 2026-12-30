/**
 * Voicing a narration script: every sentence is synthesized by itself and the clips are
 * joined, so each sentence's place in the audio is exact and one edited sentence can be
 * voiced again without touching the rest.
 */
import {
  concatMp3,
  gainMp3,
  mp3FrameMs,
  padMp3,
  MP3_GAIN_STEP_DB,
  parseMp3,
  sliceMp3,
  type Mp3Frames,
} from './mp3'
import {
  sentenceSaid,
  toneTag,
  NARRATION_OWN_VOICE,
  narrationInEnglish,
  speakable,
  spokenText,
  voiceSpeed,
  type NarrationScript,
  type NarrationSentence,
} from './narration-text'

export interface VoiceSettings {
  voice?: string
  language?: string
  speed?: number
}

/** Speaks one text; resolves to MP3 bytes. */
export type SpeechSynth = (
  text: string,
  settings: VoiceSettings,
  signal?: AbortSignal,
) => Promise<Uint8Array>

export interface SpeechMeasure {
  /** The loudest sample in dBFS; null when the clip is silent */
  peakDb: number | null
  /** How long the clip goes on after its last sound */
  tailMs: number
}

/** What a clip sounds like; null when it cannot be told. */
export type SpeechLevel = (mp3: Uint8Array) => Promise<SpeechMeasure | null>

/** Where the loudest sample of a sentence is brought to: the level the voices are made at */
export const SPEECH_PEAK_DB = -2
/** Silence between a sentence and the next one: part of its place in the audio */
export const SENTENCE_PAUSE_MS = 100
const MAX_LIFT_STEPS = 30

/** Gain steps that bring a clip peaking at `peakDb` up to the level of the others; never down. */
export function liftSteps(peakDb: number): number {
  if (!Number.isFinite(peakDb)) return 0
  return Math.max(
    0,
    Math.min(MAX_LIFT_STEPS, Math.floor((SPEECH_PEAK_DB - peakDb) / MP3_GAIN_STEP_DB)),
  )
}

/**
 * A clip made to end `pauseMs` after its last sound: voices return clips that trail off into
 * silence of their own, a different length each time.
 */
export function endAfter(clip: Mp3Frames, tailMs: number, pauseMs: number): Mp3Frames {
  const per = mp3FrameMs(clip)
  const cut = Math.min(clip.frames.length - 1, Math.max(0, Math.floor((tailMs - pauseMs) / per)))
  const kept = { ...clip, frames: clip.frames.slice(0, clip.frames.length - cut) }
  return padMp3(kept, pauseMs - (tailMs - cut * per))
}

export interface VoicedNarration {
  script: NarrationScript
  audio: { bytes: Uint8Array; ext: 'mp3'; durationMs: number }
  /** Sentences that were synthesized this time */
  synthesized: number
}

export interface VoiceOptions {
  /** The slide's current narration, when it was made from this script: unchanged sentences are cut from it */
  current?: Uint8Array | null
  /** Voice every sentence again, changed or not */
  all?: boolean
  /** These sentences are voiced again; the others are kept where `current` still says them */
  only?: ReadonlySet<number>
  signal?: AbortSignal
  onProgress?: (done: number, total: number) => void
  /**
   * Measures a clip, so a sentence the voice service returns quiet is brought up to the others
   * and each one is followed by the same pause. Without it the pause comes on top of the
   * clip's own silence.
   */
  level?: SpeechLevel
  /** Sentences synthesized at the same time */
  concurrency?: number
}

const sameVoice = (a: VoiceSettings, b: VoiceSettings): boolean =>
  (a.voice ?? '') === (b.voice ?? '') &&
  (a.language ?? '') === (b.language ?? '') &&
  (a.speed ?? 1) === (b.speed ?? 1)

export async function voiceNarrationScript(
  script: NarrationScript,
  asked: VoiceSettings,
  synth: SpeechSynth,
  opts: VoiceOptions = {},
): Promise<VoicedNarration> {
  const settings = { ...asked, speed: voiceSpeed(asked.voice, asked.speed) }
  const sentences = script.sentences.filter((s) => s.text.trim())
  if (!sentences.length) throw new Error('the script has no sentences')
  const english = narrationInEnglish(settings.language ?? script.language)
  // a person's own voice comes from a service that would read the tag out
  const tag = settings.voice === NARRATION_OWN_VOICE ? '' : toneTag(script.tone)
  const current = opts.current ? parseMp3(opts.current) : null
  const reusable = !!current && !opts.all && (opts.only != null || sameVoice(script, settings))
  const clips: Array<Mp3Frames | null> = sentences.map((s, i) => {
    if (!reusable || !sentenceSaid(s, english, tag) || opts.only?.has(i)) return null
    const cut = sliceMp3(current!, s.startMs!, s.endMs!)
    return cut.frames.length ? cut : null
  })
  const todo = clips.flatMap((c, i) => (c ? [] : [i]))
  const hear = async (bytes: Uint8Array): Promise<SpeechMeasure | null> =>
    opts.level ? opts.level(bytes).catch(() => null) : null
  // a sentence kept from audio made before clips were measured still has its long ending
  for (const [i, kept] of clips.entries()) {
    const heard = kept && (await hear(concatMp3([kept])!.bytes))
    if (kept && heard) clips[i] = endAfter(kept, heard.tailMs, SENTENCE_PAUSE_MS)
  }
  let done = 0
  opts.onProgress?.(0, todo.length)
  const queue = [...todo]
  const worker = async (): Promise<void> => {
    for (let i = queue.shift(); i != null; i = queue.shift()) {
      if (opts.signal?.aborted) throw new Error('aborted')
      const bytes = await synth(
        tag + speakable(spokenText(sentences[i]!), english),
        settings,
        opts.signal,
      )
      const clip = parseMp3(bytes)
      if (!clip) throw new Error('the voice service returned audio that is not MP3')
      const heard = await hear(bytes)
      const levelled = heard?.peakDb == null ? clip : gainMp3(clip, liftSteps(heard.peakDb))
      clips[i] = heard
        ? endAfter(levelled, heard.tailMs, SENTENCE_PAUSE_MS)
        : padMp3(levelled, SENTENCE_PAUSE_MS)
      opts.onProgress?.(++done, todo.length)
    }
  }
  await Promise.all(
    Array.from({ length: Math.min(opts.concurrency ?? 3, todo.length) }, () => worker()),
  )
  let joined = concatMp3(clips as Mp3Frames[])
  if (!joined && todo.length < sentences.length) {
    // the new clips do not match the old audio's format: voice the rest again too
    return voiceNarrationScript(script, asked, synth, { ...opts, all: true, only: undefined })
  }
  if (!joined) throw new Error('the voiced sentences do not share an audio format')
  const voiced = sentences.map((s, i): NarrationSentence => {
    const span = joined!.spans[i]!
    const spoken = spokenText(s)
    // a clip that was kept said the same
    const sent = tag + speakable(spoken, english)
    const { sent: _sent, ...rest } = s
    return {
      ...rest,
      startMs: span.startMs,
      endMs: span.endMs,
      voiced: spoken,
      ...(sent !== spoken ? { sent } : {}),
    }
  })
  joined = joined!
  // the script says what it was voiced with: the default voice is no voice named
  const { voice: _voice, language: _language, speed: _speed, ...rest } = script
  return {
    script: {
      ...rest,
      ...(settings.voice ? { voice: settings.voice } : {}),
      ...(settings.language ? { language: settings.language } : {}),
      ...(settings.speed && settings.speed !== 1 ? { speed: settings.speed } : {}),
      sentences: voiced,
    },
    audio: { bytes: joined.bytes, ext: 'mp3', durationMs: joined.durationMs },
    synthesized: todo.length,
  }
}
