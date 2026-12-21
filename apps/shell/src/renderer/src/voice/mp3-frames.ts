export interface Mp3Frame {
  data: Uint8Array
  sampleRate: number
  samples: number
}

const BITRATES_V1 = [0, 32, 40, 48, 56, 64, 80, 96, 112, 128, 160, 192, 224, 256, 320]
const BITRATES_V2 = [0, 8, 16, 24, 32, 40, 48, 56, 64, 80, 96, 112, 128, 144, 160]
const SAMPLE_RATES = [44100, 48000, 32000]

/** The Layer III frame a header at `at` announces, or null where there is no such header. */
function frameAt(
  bytes: Uint8Array,
  at: number,
): { length: number; sampleRate: number; samples: number } | null {
  if (bytes[at] !== 0xff || (bytes[at + 1]! & 0xe0) !== 0xe0) return null
  const version = (bytes[at + 1]! >> 3) & 3
  const layer = (bytes[at + 1]! >> 1) & 3
  const bitrateIndex = bytes[at + 2]! >> 4
  const rateIndex = (bytes[at + 2]! >> 2) & 3
  if (version === 1 || layer !== 1 || bitrateIndex === 0 || bitrateIndex === 15 || rateIndex === 3)
    return null
  const first = version === 3
  const sampleRate = SAMPLE_RATES[rateIndex]! >> (first ? 0 : version === 2 ? 1 : 2)
  const bitrate = (first ? BITRATES_V1 : BITRATES_V2)[bitrateIndex]! * 1000
  const samples = first ? 1152 : 576
  const padding = (bytes[at + 2]! >> 1) & 1
  return {
    length: Math.floor(((samples / 8) * bitrate) / sampleRate) + padding,
    sampleRate,
    samples,
  }
}

/** Cuts an MP3 stream that arrives in arbitrary pieces into its frames. */
export function createMp3Splitter(): (chunk: Uint8Array) => Mp3Frame[] {
  let rest: Uint8Array = new Uint8Array(0)
  let skip = 0
  return (chunk) => {
    const bytes = new Uint8Array(rest.length + chunk.length)
    bytes.set(rest)
    bytes.set(chunk, rest.length)
    const frames: Mp3Frame[] = []
    let at = Math.min(skip, bytes.length)
    skip -= at
    while (!skip) {
      if (bytes.length - at < 10) break
      if (bytes[at] === 0x49 && bytes[at + 1] === 0x44 && bytes[at + 2] === 0x33) {
        const size =
          (bytes[at + 6]! << 21) | (bytes[at + 7]! << 14) | (bytes[at + 8]! << 7) | bytes[at + 9]!
        const end = at + 10 + size
        skip = Math.max(0, end - bytes.length)
        at = Math.min(end, bytes.length)
        continue
      }
      const frame = frameAt(bytes, at)
      if (!frame) {
        at++
        continue
      }
      if (bytes.length - at < frame.length) break
      frames.push({
        data: bytes.slice(at, at + frame.length),
        sampleRate: frame.sampleRate,
        samples: frame.samples,
      })
      at += frame.length
    }
    rest = bytes.slice(at)
    return frames
  }
}
