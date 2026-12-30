import { OWN_VOICE_MAX_SECONDS, OWN_VOICE_SAMPLE_RATE } from '../../../shared/voice-shell-api'

export function floatToPcm16(samples: Float32Array): ArrayBuffer {
  const pcm = new Int16Array(samples.length)
  for (let i = 0; i < samples.length; i++) {
    const value = Math.max(-1, Math.min(1, samples[i]!))
    pcm[i] = Math.round(value < 0 ? value * 0x8000 : value * 0x7fff)
  }
  return pcm.buffer
}

/** A recording or an audio file as the mono PCM16 a voice is made of; rejects what is not audio. */
export async function ownVoiceSample(audio: Blob): Promise<{ pcm: ArrayBuffer; seconds: number }> {
  const context = new AudioContext()
  let decoded: AudioBuffer
  try {
    decoded = await context.decodeAudioData(await audio.arrayBuffer())
  } finally {
    void context.close()
  }
  const seconds = Math.min(decoded.duration, OWN_VOICE_MAX_SECONDS)
  const frames = Math.max(1, Math.floor(seconds * OWN_VOICE_SAMPLE_RATE))
  const offline = new OfflineAudioContext(1, frames, OWN_VOICE_SAMPLE_RATE)
  const source = offline.createBufferSource()
  source.buffer = decoded
  source.connect(offline.destination)
  source.start()
  const rendered = await offline.startRendering()
  return { pcm: floatToPcm16(rendered.getChannelData(0)), seconds }
}
