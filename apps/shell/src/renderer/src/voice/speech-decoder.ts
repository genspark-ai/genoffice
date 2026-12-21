import { createMp3Splitter } from './mp3-frames'

export interface SpeechDecoder {
  push(mp3: ArrayBuffer): void
  /** resolves once everything pushed has been decoded */
  end(): Promise<void>
  close(): void
}

const IN_HAND_MS = 200
const STRETCH_MS = 60

/**
 * How much audio to collect before handing it to a player with `queuedMs` still to play: what the
 * queue lacks of 200 ms. On a slow link the next stretch is otherwise late for the one playing.
 */
export const stretchMs = (queuedMs: number): number =>
  Math.max(STRETCH_MS, IN_HAND_MS - Math.max(0, queuedMs))

/** Joins decoded pieces until there are `needMs()` of them, so the player gets stretches, not frames. */
export function createStretcher(
  needMs: () => number,
  onPcm: (samples: Float32Array, sampleRate: number) => void,
): { add(samples: Float32Array, sampleRate: number): void; flush(): void } {
  let pieces: Float32Array[] = []
  let length = 0
  let rate = 0
  const flush = (): void => {
    if (!length) return
    const joined = new Float32Array(length)
    let at = 0
    for (const piece of pieces) {
      joined.set(piece, at)
      at += piece.length
    }
    pieces = []
    length = 0
    onPcm(joined, rate)
  }
  return {
    add(samples, sampleRate) {
      if (sampleRate !== rate) flush()
      rate = sampleRate
      pieces.push(samples)
      length += samples.length
      if (length >= (needMs() / 1000) * rate) flush()
    },
    flush,
  }
}

/** An MP3 stream decoded as it arrives. */
export function createSpeechDecoder(
  onPcm: (samples: Float32Array, sampleRate: number) => void,
): SpeechDecoder {
  const split = createMp3Splitter()
  let failed = false
  let configured = false
  let timestamp = 0
  const decoder = new AudioDecoder({
    output: (data) => {
      const samples = new Float32Array(data.numberOfFrames)
      data.copyTo(samples, { planeIndex: 0, format: 'f32-planar' })
      onPcm(samples, data.sampleRate)
      data.close()
    },
    error: (error) => {
      failed = true
      console.warn('voice: the reply audio could not be decoded', error)
    },
  })
  return {
    push(mp3) {
      for (const frame of split(new Uint8Array(mp3))) {
        if (failed) return
        if (!configured) {
          decoder.configure({ codec: 'mp3', sampleRate: frame.sampleRate, numberOfChannels: 1 })
          configured = true
        }
        decoder.decode(new EncodedAudioChunk({ type: 'key', timestamp, data: frame.data }))
        timestamp += (frame.samples / frame.sampleRate) * 1e6
      }
    },
    async end() {
      if (configured && !failed) await decoder.flush().catch(() => {})
    },
    close() {
      if (decoder.state !== 'closed') decoder.close()
    },
  }
}
