/**
 * MP3 as a list of frames: enough to join clips end to end, cut one back out at a frame
 * boundary and tell how long it plays, without decoding.
 */

const BITRATES_V1_L3 = [0, 32, 40, 48, 56, 64, 80, 96, 112, 128, 160, 192, 224, 256, 320]
const BITRATES_V2_L3 = [0, 8, 16, 24, 32, 40, 48, 56, 64, 80, 96, 112, 128, 144, 160]
const SAMPLE_RATES = [44100, 48000, 32000]

export interface Mp3Frames {
  /** Audio frames only: tags and the encoder's info frame are left out */
  frames: Uint8Array[]
  sampleRate: number
  samplesPerFrame: number
}

function id3v2Length(bytes: Uint8Array, at: number): number {
  if (bytes[at] !== 0x49 || bytes[at + 1] !== 0x44 || bytes[at + 2] !== 0x33) return 0
  if (at + 10 > bytes.length) return 0
  const size =
    ((bytes[at + 6]! & 0x7f) << 21) |
    ((bytes[at + 7]! & 0x7f) << 14) |
    ((bytes[at + 8]! & 0x7f) << 7) |
    (bytes[at + 9]! & 0x7f)
  return 10 + size + (bytes[at + 5]! & 0x10 ? 10 : 0)
}

function frameAt(
  bytes: Uint8Array,
  at: number,
): { length: number; sampleRate: number; samples: number } | null {
  if (at + 4 > bytes.length || bytes[at] !== 0xff || (bytes[at + 1]! & 0xe0) !== 0xe0) return null
  const version = (bytes[at + 1]! >> 3) & 3
  const layer = (bytes[at + 1]! >> 1) & 3
  if (version === 1 || layer !== 1) return null
  const bitrateIdx = bytes[at + 2]! >> 4
  const rateIdx = (bytes[at + 2]! >> 2) & 3
  if (bitrateIdx === 0 || bitrateIdx === 15 || rateIdx === 3) return null
  const v1 = version === 3
  const bitrate = (v1 ? BITRATES_V1_L3 : BITRATES_V2_L3)[bitrateIdx]! * 1000
  const sampleRate = SAMPLE_RATES[rateIdx]! / (v1 ? 1 : version === 2 ? 2 : 4)
  const padding = (bytes[at + 2]! >> 1) & 1
  const samples = v1 ? 1152 : 576
  const length = Math.floor(((samples / 8) * bitrate) / sampleRate) + padding
  return length > 4 ? { length, sampleRate, samples } : null
}

function isInfoFrame(frame: Uint8Array): boolean {
  const head = Buffer.from(frame.buffer, frame.byteOffset, Math.min(frame.length, 48)).toString(
    'latin1',
  )
  return head.includes('Xing') || head.includes('Info')
}

/** The clip's audio frames; null when the bytes are not MPEG Layer III. */
export function parseMp3(bytes: Uint8Array): Mp3Frames | null {
  const frames: Uint8Array[] = []
  let sampleRate = 0
  let samplesPerFrame = 0
  let at = 0
  while (at < bytes.length) {
    const tag = id3v2Length(bytes, at)
    if (tag) {
      at += tag
      continue
    }
    const frame = frameAt(bytes, at)
    if (!frame || at + frame.length > bytes.length) {
      at++
      continue
    }
    // a sync word inside a tag or junk is not followed by another frame
    const next = at + frame.length
    if (next < bytes.length && !frameAt(bytes, next) && !frames.length) {
      at++
      continue
    }
    const data = bytes.subarray(at, next)
    if (frames.length || !isInfoFrame(data)) {
      if (!sampleRate) {
        sampleRate = frame.sampleRate
        samplesPerFrame = frame.samples
      } else if (frame.sampleRate !== sampleRate) return null
      frames.push(data)
    }
    at = next
  }
  return frames.length ? { frames, sampleRate, samplesPerFrame } : null
}

export const mp3FrameMs = (mp3: Pick<Mp3Frames, 'sampleRate' | 'samplesPerFrame'>): number =>
  (mp3.samplesPerFrame * 1000) / mp3.sampleRate

export const mp3DurationMs = (mp3: Mp3Frames): number =>
  Math.round(mp3.frames.length * mp3FrameMs(mp3))

/** The frames of `mp3` that play between two times, cut at the nearest frame boundaries. */
export function sliceMp3(mp3: Mp3Frames, startMs: number, endMs: number): Mp3Frames {
  const per = mp3FrameMs(mp3)
  return {
    ...mp3,
    frames: mp3.frames.slice(Math.round(startMs / per), Math.round(endMs / per)),
  }
}

/** One step of a frame's gain field: 2^(1/4) in amplitude */
export const MP3_GAIN_STEP_DB = 1.505

/** Bit offsets, from the frame's start, of the gain field of each granule and channel. */
function gainFields(frame: Uint8Array): number[] {
  const v1 = ((frame[1]! >> 3) & 3) === 3
  const channels = frame[3]! >> 6 === 3 ? 1 : 2
  const side = (frame[1]! & 1 ? 4 : 6) * 8
  const first = v1 ? 9 + (channels === 1 ? 5 : 3) + 4 * channels : 8 + channels
  const each = v1 ? 59 : 63
  return Array.from(
    { length: (v1 ? 2 : 1) * channels },
    (_, i) => side + first + i * each + 21,
  ).filter((bit) => bit + 8 <= frame.length * 8)
}

function crc16(frame: Uint8Array, bytes: number[]): number {
  let crc = 0xffff
  for (const at of bytes)
    for (let bit = 7; bit >= 0; bit--) {
      const top = ((crc >> 15) ^ (frame[at]! >> bit)) & 1
      crc = ((crc << 1) & 0xffff) ^ (top ? 0x8005 : 0)
    }
  return crc
}

/**
 * The clip louder or quieter by `steps` of MP3_GAIN_STEP_DB, without decoding: every frame
 * says how much its samples are scaled, and that number is moved.
 */
export function gainMp3(mp3: Mp3Frames, steps: number): Mp3Frames {
  if (!steps) return mp3
  const frames = mp3.frames.map((src) => {
    const frame = Uint8Array.from(src)
    for (const bit of gainFields(frame)) {
      const at = bit >> 3
      const shift = 8 - (bit & 7)
      const pair = (frame[at]! << 8) | (frame[at + 1] ?? 0)
      const gain = Math.max(0, Math.min(255, ((pair >> shift) & 0xff) + steps))
      const next = (pair & ~(0xff << shift)) | (gain << shift)
      frame[at] = next >> 8
      if (at + 1 < frame.length) frame[at + 1] = next & 0xff
    }
    if (!(frame[1]! & 1)) {
      const v1 = ((frame[1]! >> 3) & 3) === 3
      const mono = frame[3]! >> 6 === 3
      const side = v1 ? (mono ? 17 : 32) : mono ? 9 : 17
      const crc = crc16(frame, [2, 3, ...Array.from({ length: side }, (_, i) => 6 + i)])
      frame[4] = crc >> 8
      frame[5] = crc & 0xff
    }
    return frame
  })
  return { ...mp3, frames }
}

/** A frame of silence in the format of `like`: its header, and nothing coded after it. */
function silentFrame(like: Uint8Array): Uint8Array {
  const frame = new Uint8Array(like.length)
  frame.set(like.subarray(0, 4))
  frame[1] = frame[1]! | 1
  return frame
}

/** The clip with `ms` of silence after it, to the nearest frame. */
export function padMp3(mp3: Mp3Frames, ms: number): Mp3Frames {
  const like = mp3.frames[0]
  const count = Math.round(ms / mp3FrameMs(mp3))
  if (!like || count <= 0) return mp3
  const quiet = silentFrame(like)
  return { ...mp3, frames: [...mp3.frames, ...Array.from({ length: count }, () => quiet)] }
}

/**
 * Clips joined end to end, and where each one starts and ends in the result. Clips that
 * do not share a sample rate cannot be joined frame by frame: null.
 */
export function concatMp3(clips: Mp3Frames[]): {
  bytes: Uint8Array
  durationMs: number
  spans: Array<{ startMs: number; endMs: number }>
} | null {
  const first = clips[0]
  if (!first) return null
  if (
    clips.some(
      (c) => c.sampleRate !== first.sampleRate || c.samplesPerFrame !== first.samplesPerFrame,
    )
  )
    return null
  const per = mp3FrameMs(first)
  const spans: Array<{ startMs: number; endMs: number }> = []
  const parts: Uint8Array[] = []
  let count = 0
  for (const clip of clips) {
    const startMs = Math.round(count * per)
    count += clip.frames.length
    spans.push({ startMs, endMs: Math.round(count * per) })
    parts.push(...clip.frames)
  }
  return { bytes: Buffer.concat(parts), durationMs: Math.round(count * per), spans }
}
