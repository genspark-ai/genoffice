import type { SpeechMeasure } from '@genoffice/pptx-engine'

const WINDOW_S = 0.01
/** Below the clip's loudest moment by this much, a moment counts as silence */
const SILENCE_DB = -40

/** How loud a voiced clip is and how long it trails off; null when it does not decode. */
export async function measureSpeech(mp3: Uint8Array): Promise<SpeechMeasure | null> {
  const audio = await new OfflineAudioContext(1, 1, 44100).decodeAudioData(
    Uint8Array.from(mp3).buffer,
  )
  const size = Math.round(audio.sampleRate * WINDOW_S)
  const energy = new Float64Array(Math.ceil(audio.length / size))
  let peak = 0
  for (let c = 0; c < audio.numberOfChannels; c++) {
    const data = audio.getChannelData(c)
    for (let i = 0; i < data.length; i++) {
      const v = data[i]!
      peak = Math.max(peak, Math.abs(v))
      energy[Math.floor(i / size)]! += v * v
    }
  }
  if (!(peak > 0)) return { peakDb: null, tailMs: 0 }
  const floor = Math.max(...energy) * 10 ** (SILENCE_DB / 10)
  let last = energy.length - 1
  while (last > 0 && energy[last]! < floor) last--
  return {
    peakDb: 20 * Math.log10(peak),
    tailMs: Math.max(0, Math.round((audio.duration - (last + 1) * WINDOW_S) * 1000)),
  }
}
