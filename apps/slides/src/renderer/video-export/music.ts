/**
 * The music under a narrated video: a short loop made here from sines, so nothing is shipped
 * or fetched. It sits well under the voice, comes up a little where nobody speaks, and fades
 * in and out with the video.
 */
import { AUDIO_SAMPLE_RATE } from './encoder'

export type VideoMusic = 'none' | 'soft' | 'bright'

const RATE = AUDIO_SAMPLE_RATE
const NOTES: Record<string, number> = { C: -9, D: -7, E: -5, F: -4, G: -2, A: 0, B: 2 }
const hz = (note: string): number =>
  440 * 2 ** ((NOTES[note[0]!]! + (Number(note.slice(1)) - 4) * 12) / 12)

interface Score {
  /** Seconds a chord lasts */
  bar: number
  chords: string[][]
  pad: number
  /** Notes plucked in a bar, as indexes into the chord, an octave up */
  pluck: number[]
  pluckGain: number
  pluckDecay: number
  /** Beats of the bar (out of 4) the root is sounded on */
  bass: number[]
}

const SCORES: Record<Exclude<VideoMusic, 'none'>, Score> = {
  soft: {
    bar: 4,
    chords: [
      ['C3', 'G3', 'E4', 'B4'],
      ['A2', 'G3', 'C4', 'E4'],
      ['F2', 'A3', 'C4', 'E4'],
      ['G2', 'D3', 'B3', 'D4'],
    ],
    pad: 1,
    pluck: [0, 2, 1, 3],
    pluckGain: 0.35,
    pluckDecay: 0.9,
    bass: [],
  },
  bright: {
    bar: 2.4,
    chords: [
      ['C3', 'G3', 'C4', 'E4'],
      ['G2', 'D3', 'B3', 'D4'],
      ['A2', 'E3', 'C4', 'E4'],
      ['F2', 'C3', 'A3', 'C4'],
    ],
    pad: 0.5,
    pluck: [0, 2, 1, 2, 3, 2, 1, 2],
    pluckGain: 0.6,
    pluckDecay: 0.22,
    bass: [0, 2],
  },
}

const loops = new Map<VideoMusic, Float32Array>()

/** One round of the music, peaking at 1; its end runs into its start. */
export function musicLoop(kind: Exclude<VideoMusic, 'none'>): Float32Array {
  const made = loops.get(kind)
  if (made) return made
  const score = SCORES[kind]
  const bar = Math.round(score.bar * RATE)
  const out = new Float32Array(bar * score.chords.length)
  /** A note from `at`, written round the end of the loop so the loop has no seam */
  const sound = (at: number, length: number, wave: (t: number) => number): void => {
    const n = Math.round(length * RATE)
    for (let i = 0; i < n; i++) out[(at + i) % out.length]! += wave(i / RATE)
  }
  const tau = 2 * Math.PI
  score.chords.forEach((chord, c) => {
    const start = c * bar
    for (const note of chord) {
      const f = hz(note)
      // held past the bar while the next chord comes up under it
      const held = score.bar + 1.5
      sound(start, held, (t) => {
        const env = Math.min(1, t / 1.2) * Math.min(1, (held - t) / 1.5)
        return (
          score.pad *
          env *
          0.2 *
          (Math.sin(tau * f * 1.0015 * t) +
            Math.sin(tau * f * 0.9985 * t) +
            0.25 * Math.sin(tau * 2 * f * t))
        )
      })
    }
    score.pluck.forEach((tone, k) => {
      const f = hz(chord[tone]!) * 2
      const length = score.pluckDecay * 5
      sound(start + Math.round((k * bar) / score.pluck.length), length, (t) => {
        const env = Math.min(1, t / 0.004) * Math.exp(-t / score.pluckDecay)
        return score.pluckGain * env * (Math.sin(tau * f * t) + 0.2 * Math.sin(tau * 3 * f * t))
      })
    })
    for (const beat of score.bass) {
      const f = hz(chord[0]!)
      sound(start + Math.round((beat * bar) / 4), 1.2, (t) => {
        const env = Math.min(1, t / 0.01) * Math.exp(-t / 0.35)
        return 0.7 * env * Math.sin(tau * f * t)
      })
    }
  })
  let peak = 0
  for (const v of out) peak = Math.max(peak, Math.abs(v))
  for (let i = 0; i < out.length; i++) out[i]! /= peak
  loops.set(kind, out)
  return out
}

/** The music's level where nobody speaks, and under the voice */
const OPEN_GAIN = 0.12
const UNDER_GAIN = 0.06
const FADE_IN = 1.5
const FADE_OUT = 2.5
/** How fast the music gives way to the voice and comes back */
const DUCK_SECONDS = 0.3

export interface MusicBed {
  /**
   * Adds the music to `buf`, which starts `at` samples into the video; a voice speaks in it
   * from `voiceFrom` to `voiceTo` (samples of `buf`).
   */
  add: (buf: Float32Array, at: number, voiceFrom: number, voiceTo: number) => void
}

export function musicBed(kind: VideoMusic, totalSamples: number): MusicBed | null {
  if (kind === 'none') return null
  const loop = musicLoop(kind)
  const step = 1 - Math.exp(-1 / (DUCK_SECONDS * RATE))
  let gain = OPEN_GAIN
  return {
    add(buf, at, voiceFrom, voiceTo) {
      for (let i = 0; i < buf.length; i++) {
        gain += ((i >= voiceFrom && i < voiceTo ? UNDER_GAIN : OPEN_GAIN) - gain) * step
        const t = (at + i) / RATE
        const edge = Math.max(
          0,
          Math.min(1, t / FADE_IN, (totalSamples - at - i) / RATE / FADE_OUT),
        )
        buf[i]! += loop[(at + i) % loop.length]! * gain * edge
      }
    },
  }
}
