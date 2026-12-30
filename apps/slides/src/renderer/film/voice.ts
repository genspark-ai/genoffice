/**
 * The voice of a film: each scene's lines as one recording, levelled, told apart line by line,
 * laid on the film's clock and mixed over whatever sound the script placed.
 */
import { spokenSeconds, type FilmPlan } from '@genoffice/pipelines/slides/film-prompts'
import { FILM_AUDIO_RATE, integratedLoudness, masterFilmSound } from './loudness'
import type { FilmRunner } from './runner'

type Samples = Float32Array<ArrayBuffer>

const WINDOW = Math.round(0.01 * FILM_AUDIO_RATE)
// below the clip's loudest moment by this much, a moment counts as silence (as narration takes it)
const SILENCE_DB = -40
const EDGE = 2
// every scene is brought to one loudness, its loudest sample no higher than narration's
const SPEECH_LUFS = -18
const SPEECH_PEAK = 10 ** (-2 / 20)
// a pause between two lines is at least this long
const PAUSE_WINDOWS = 6
const MIN_LINE_SECONDS = 0.3
// how far under the voice the script's own sound sits, in LU
const BED_UNDER_VOICE = 13

function energies(x: Samples): Float64Array {
  const out = new Float64Array(Math.ceil(x.length / WINDOW))
  for (let i = 0; i < x.length; i++) out[Math.floor(i / WINDOW)]! += x[i]! * x[i]!
  return out
}

/**
 * A recorded scene as mono samples at the film's rate: the silence a voice leaves at its ends
 * cut away, and its level brought to the one every scene is heard at.
 */
export async function decodeSpeech(mp3: Uint8Array): Promise<Samples | null> {
  try {
    const ctx = new OfflineAudioContext(1, 1, FILM_AUDIO_RATE)
    const buffer = await ctx.decodeAudioData(new Uint8Array(mp3).buffer)
    const mono = new Float32Array(buffer.length)
    for (let c = 0; c < buffer.numberOfChannels; c++) {
      const ch = buffer.getChannelData(c)
      for (let i = 0; i < mono.length; i++) mono[i]! += ch[i]! / buffer.numberOfChannels
    }
    return levelSpeech(mono)
  } catch {
    return null
  }
}

export function levelSpeech(mono: Samples): Samples | null {
  const energy = energies(mono)
  const floor = Math.max(...energy) * 10 ** (SILENCE_DB / 10)
  if (!(floor > 0)) return null
  let first = 0
  let last = energy.length - 1
  while (first < last && energy[first]! < floor) first++
  while (last > first && energy[last]! < floor) last--
  const clip = mono.slice(
    Math.max(0, first - EDGE) * WINDOW,
    Math.min(mono.length, (last + 1 + EDGE) * WINDOW),
  )
  if (clip.length < FILM_AUDIO_RATE * 0.1) return null
  let peak = 0
  for (const v of clip) peak = Math.max(peak, Math.abs(v))
  const loud = integratedLoudness(clip, clip)
  const gain = Math.min(
    SPEECH_PEAK / peak,
    Number.isFinite(loud) ? 10 ** ((SPEECH_LUFS - loud) / 20) : Infinity,
  )
  for (let i = 0; i < clip.length; i++) clip[i]! *= gain
  return clip
}

/**
 * When each line of a scene ends in its recording, in seconds. The lines were spoken as one
 * text: each is expected where its share of the words puts it, and ends at the pause the
 * voice made nearest to that.
 */
export function lineEnds(clip: Samples, lines: readonly string[]): number[] {
  const total = clip.length / FILM_AUDIO_RATE
  if (lines.length < 2) return [total]
  const energy = energies(clip)
  const floor = Math.max(...energy) * 10 ** (SILENCE_DB / 10)
  const pauses: number[] = []
  for (let i = 0, from = -1; i <= energy.length; i++) {
    const quiet = i < energy.length && energy[i]! < floor
    if (quiet && from < 0) from = i
    if (!quiet && from >= 0) {
      if (i - from >= PAUSE_WINDOWS && from > 0 && i < energy.length)
        pauses.push((((from + i) / 2) * WINDOW) / FILM_AUDIO_RATE)
      from = -1
    }
  }
  const weights = lines.map(spokenSeconds)
  const whole = weights.reduce((a, b) => a + b, 0)
  const reach = (total / lines.length) * 0.45
  const ends: number[] = []
  let said = 0
  for (let i = 0; i < lines.length - 1; i++) {
    said += weights[i]!
    const expected = (said / whole) * total
    const after = (ends[i - 1] ?? 0) + MIN_LINE_SECONDS
    const near = pauses
      .filter((p) => p >= after && p <= total - MIN_LINE_SECONDS && Math.abs(p - expected) <= reach)
      .sort((a, b) => Math.abs(a - expected) - Math.abs(b - expected))[0]
    ends.push(near ?? Math.max(after, expected))
  }
  return [...ends, total]
}

/**
 * How slowly a recording says its text: the seconds it is voiced for, over the seconds the
 * words take at a natural pace. Pauses count on neither side, so a comma does not read as slow.
 */
export function speechPace(clip: Samples, say: string): number {
  const energy = energies(clip)
  const floor = Math.max(...energy) * 10 ** (SILENCE_DB / 10)
  let voiced = 0
  for (const e of energy) if (e >= floor) voiced++
  return (voiced * WINDOW) / FILM_AUDIO_RATE / spokenSeconds(say.replace(/\p{P}/gu, ' '))
}

/** The scenes where the plan puts them, as one track; null when no scene was recorded. */
export function voiceTrack(plan: FilmPlan, clips: ReadonlyArray<Samples | null>): Samples | null {
  if (!clips.some(Boolean)) return null
  const track = new Float32Array(Math.round(plan.seconds * FILM_AUDIO_RATE))
  plan.scenes.forEach((scene, i) => {
    const clip = clips[i]
    if (!clip) return
    const at = Math.round(scene.lines[0]!.start * FILM_AUDIO_RATE)
    track.set(clip.subarray(0, Math.max(0, track.length - at)), at)
  })
  return track
}

/**
 * The film's soundtrack as it plays and exports: the voice in front, the script's sound under
 * it, brought to one loudness. Null when there is nothing to hear.
 */
export async function filmSound(
  runner: FilmRunner,
  voice: Samples | null,
): Promise<{ left: Samples; right: Samples } | null> {
  const { left, right } = await runner.sound()
  if (voice) {
    const spoken = integratedLoudness(voice, voice)
    const bed = integratedLoudness(left, right)
    const gain =
      Number.isFinite(spoken) && Number.isFinite(bed)
        ? Math.min(1, 10 ** ((spoken - BED_UNDER_VOICE - bed) / 20))
        : 1
    const n = Math.min(left.length, voice.length)
    for (let i = 0; i < left.length; i++) {
      const v = i < n ? voice[i]! : 0
      left[i] = left[i]! * gain + v
      right[i] = right[i]! * gain + v
    }
  }
  return masterFilmSound(left, right) ? { left, right } : null
}
