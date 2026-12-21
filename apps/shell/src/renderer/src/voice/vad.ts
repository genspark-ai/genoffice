/**
 * Utterance detector over fixed-size frames of mono samples.
 *
 * Speech starts once frames count as speech for `startMs` and ends after
 * `endMs` that do not; the frames just before the start are kept so the first
 * syllable is not clipped. What counts as speech is the speech model's score
 * when the caller has one, and otherwise the level: above a threshold that
 * rides the noise floor, so a fan or a quiet room both work without tuning.
 *
 * A voice counts only when it is near: somebody talking across the room is
 * speech to the model too, and would hold a sentence open until it runs out.
 * Near is judged against how loud the speaker's own voice has been.
 */

export interface VadOptions {
  sampleRate: number
  startMs?: number
  endMs?: number
  preRollMs?: number
  maxMs?: number
  minMs?: number
  pauseMs?: number
}

export interface VadFrameResult {
  level: number
  speaking: boolean
  /** set on the frame speech starts: the audio kept from just before it, this frame included */
  started?: Float32Array
  /** the speaker has gone quiet for `pauseMs`: what was said so far may be all of it */
  paused?: boolean
  /** a sound after `paused`: it was not all of it */
  resumed?: boolean
  /** a far voice had opened the utterance and the speaker has now begun: it starts over from here */
  restarted?: Float32Array
  /** set on the frame that ends an utterance */
  utterance?: Float32Array
  /** with `utterance`: how long the speaker had been silent by then */
  silentMs?: number
}

const FLOOR_WINDOW_MS = 2000
const FLOOR_STEADY = 2

const rms = (frame: Float32Array): number => {
  let sum = 0
  for (let i = 0; i < frame.length; i++) sum += frame[i]! * frame[i]!
  return Math.sqrt(sum / Math.max(frame.length, 1))
}

// the model's score that opens an utterance, and the lower one a syllable inside it still passes
const SPEECH_OPENS = 0.5
const SPEECH_HOLDS = 0.35

// a voice this much quieter than the speaker's is somebody further from the microphone
const NEAR = 0.25
// about half a second of the loudest voiced frames: how loud the voice in an utterance is
const LOUDEST_FRAMES = 8
// the speaker may sit back or change microphone: what their voice was is trusted less as it ages
const OWN_HALF_LIFE_MS = 120_000
const OWN_GROWS = 3
// echo cancellation may duck the speaker while a reply plays: half the level still counts as near
const PROCESSED = 0.5
const RESTART_PRE_ROLL_MS = 400
const RESTART_AFTER_MS = 1000

function loudest(levels: number[]): number {
  const top = [...levels].sort((a, b) => b - a).slice(0, LOUDEST_FRAMES)
  return top.reduce((sum, level) => sum + level, 0) / Math.max(top.length, 1)
}

/**
 * `speech` is the speech model's score for the frame, 0 to 1; without it the level decides.
 * `processed` marks a frame that came through echo cancellation, which may lower a voice's level.
 */
export function createVad(
  options: VadOptions,
): (frame: Float32Array, speech?: number, processed?: boolean) => VadFrameResult {
  const { sampleRate } = options
  const startMs = options.startMs ?? 120
  const endMs = options.endMs ?? 600
  const preRollMs = options.preRollMs ?? 300
  const maxMs = options.maxMs ?? 20_000
  const minMs = options.minMs ?? 350
  const pauseMs = options.pauseMs ?? 250

  let noise = 0.002
  let speaking = false
  let aboveMs = 0
  let belowMs = 0
  let voicedMs = 0
  let quietMs = 0
  let paused = false
  let recent: number[] = []
  let preRoll: Float32Array[] = []
  let preRollSamples = 0
  let chunks: Float32Array[] = []
  let samples = 0
  // how loud the speaker's voice was in the utterances before this one; 0 until one is known
  let own = 0
  // the voiced frames of this utterance: where each sits in `chunks`, and its level
  let voiced: Array<{ at: number; level: number }> = []
  // how loud the voice that opened this utterance was
  let opened = 0

  const flush = (): Float32Array => {
    const out = new Float32Array(samples)
    let offset = 0
    for (const chunk of chunks) {
      out.set(chunk, offset)
      offset += chunk.length
    }
    chunks = []
    samples = 0
    return out
  }

  return (frame, speech, processed = false) => {
    const level = rms(frame)
    const frameMs = (frame.length / sampleRate) * 1000
    const threshold = Math.max(0.0035, noise * 2.5)
    const voice =
      speech === undefined ? level > threshold : speech >= (speaking ? SPEECH_HOLDS : SPEECH_OPENS)
    const levels = (): number[] => voiced.map((entry) => entry.level)
    // inside an utterance the voice is measured against itself: the speaker may be quieter today
    const against = speaking ? loudest(levels()) : processed ? own * PROCESSED : own
    const loud = voice && level >= against * NEAR
    // a far voice is left out of the measure: it would lower what a short command is held to
    if (speaking && loud) voiced.push({ at: chunks.length, level })
    const heard = speaking ? loudest(levels()) : 0
    // falls fast and rises slowly, so quiet speech between words does not lift the floor
    if (!speaking)
      noise =
        level < noise ? noise * 0.7 + level * 0.3 : noise * 0.99 + Math.min(level, threshold) * 0.01

    if (!speaking) {
      own *= 2 ** (-frameMs / OWN_HALF_LIFE_MS)
      preRoll.push(frame.slice())
      preRollSamples += frame.length
      while (
        preRoll.length > 1 &&
        ((preRollSamples - preRoll[0]!.length) / sampleRate) * 1000 >= preRollMs
      ) {
        preRollSamples -= preRoll.shift()!.length
      }
      aboveMs = loud ? aboveMs + frameMs : 0
      if (aboveMs >= startMs) {
        speaking = true
        chunks = preRoll
        samples = preRollSamples
        preRoll = []
        preRollSamples = 0
        belowMs = 0
        quietMs = 0
        paused = false
        recent = []
        voicedMs = aboveMs
        aboveMs = 0
        const started = flush()
        chunks = [started]
        samples = started.length
        voiced = [{ at: 0, level }]
        opened = 0
        return { level, speaking, started }
      }
      return { level, speaking }
    }

    chunks.push(frame.slice())
    samples += frame.length
    if (!opened && voiced.length >= LOUDEST_FRAMES) opened = heard
    // a voice this much louder than the one that opened the utterance is the speaker, and what
    // came before it was said across the room
    if (opened && opened <= heard * NEAR) {
      // the speaker's part begins with its soft onset: the near frames that run into the loud ones
      let begins = voiced.findIndex((entry) => entry.level >= heard / 2)
      while (
        begins > 0 &&
        voiced[begins - 1]!.level >= heard * NEAR &&
        voiced[begins]!.at - voiced[begins - 1]!.at <= 2
      )
        begins--
      const first = voiced[begins]!.at
      const from = Math.max(1, first - Math.ceil(RESTART_PRE_ROLL_MS / frameMs))
      // a quiet second before a louder one is as likely the speaker's own lead-in: it stays.
      // Asked again with every frame: the first loud ones are too few to tell where they began
      if ((first - 1) * frameMs >= RESTART_AFTER_MS) {
        opened = heard
        chunks = chunks.slice(from)
        samples = chunks.reduce((sum, chunk) => sum + chunk.length, 0)
        voiced = voiced
          .filter((entry) => entry.at >= from && entry.level >= heard * NEAR)
          .map(({ level: was }) => ({ at: 0, level: was }))
        voicedMs = voiced.length * frameMs
        belowMs = 0
        quietMs = 0
        paused = false
        recent = []
        const restarted = flush()
        chunks = [restarted]
        samples = restarted.length
        return { level, speaking, restarted }
      }
    }
    // speech rises and falls between words and a room does not: a level that held this steady for
    // this long is the room, and one louder than the threshold it started under would otherwise
    // never end the utterance
    recent.push(level)
    if (recent.length * frameMs > FLOOR_WINDOW_MS) {
      recent.shift()
      const lowest = Math.min(...recent)
      if (Math.max(...recent) <= lowest * FLOOR_STEADY) noise = Math.max(noise, lowest)
    }
    if (loud) {
      belowMs = 0
      voicedMs += frameMs
    } else belowMs += frameMs
    // a soft last word is under the speech threshold and still part of the sentence
    const quiet = speech === undefined ? level <= Math.max(0.002, noise * 1.5) : !loud
    quietMs = quiet ? quietMs + frameMs : 0
    const lengthMs = (samples / sampleRate) * 1000
    if (belowMs < endMs && lengthMs < maxMs) {
      if (paused && !quiet) {
        paused = false
        return { level, speaking, resumed: true }
      }
      if (!paused && quietMs >= pauseMs && voicedMs >= minMs) {
        paused = true
        return { level, speaking, paused }
      }
      return { level, speaking }
    }

    speaking = false
    const utterance = flush()
    const longEnough = voicedMs >= minMs
    // the frame that ends it can itself be the speaker going on
    const resumed = paused && !quiet
    const silentMs = belowMs
    voicedMs = 0
    belowMs = 0
    if (!longEnough) return { level, speaking }
    // one loud moment must not shut the speaker out, and a far voice that got in must not pull it down
    if (!own) own = heard
    else if (heard > own) own = Math.min((own + heard) / 2, own * OWN_GROWS)
    else if (heard >= own / 2) own = own * 0.8 + heard * 0.2
    return resumed
      ? { level, speaking, utterance, silentMs, resumed }
      : { level, speaking, utterance, silentMs }
  }
}

export function toPcm16(samples: Float32Array): ArrayBuffer {
  const out = new Int16Array(samples.length)
  for (let i = 0; i < samples.length; i++) {
    const v = Math.max(-1, Math.min(1, samples[i]!))
    out[i] = v < 0 ? v * 0x8000 : v * 0x7fff
  }
  return out.buffer
}
