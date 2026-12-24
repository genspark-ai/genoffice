/** The bytes and display size of one \pict group. */
import type { PictureMediaType } from '../drawings'
import type { PictureDraft } from './model'

export interface PictData {
  kind: string | undefined
  /** ranges of hex text in the source */
  hex: Array<[number, number]>
  /** ranges of \bin payloads in the source */
  binary: Array<[number, number]>
  values: Record<string, number>
}

const MEDIA_TYPES: Record<string, PictureMediaType> = {
  pngblip: 'image/png',
  jpegblip: 'image/jpeg',
  emfblip: 'image/x-emf',
  wmetafile: 'image/x-wmf',
  dibitmap: 'image/bmp',
}

const DEFAULT_TWIPS = 1440
const MAX_TWIPS = 31680
const PLACEABLE_KEY = 0x9ac6cdd7

function hexDigit(byte: number): number {
  if (byte >= 0x30 && byte <= 0x39) return byte - 0x30
  const lower = byte | 0x20
  return lower >= 0x61 && lower <= 0x66 ? lower - 0x61 + 10 : -1
}

function pictureBytes(data: PictData, source: Uint8Array): Uint8Array {
  if (data.binary.length > 0) {
    const total = data.binary.reduce((sum, [start, end]) => sum + end - start, 0)
    const out = new Uint8Array(total)
    let at = 0
    for (const [start, end] of data.binary) {
      out.set(source.subarray(start, end), at)
      at += end - start
    }
    return out
  }
  const length = data.hex.reduce((sum, [start, end]) => sum + end - start, 0)
  const out = new Uint8Array(length >> 1)
  let at = 0
  let high = -1
  for (const [start, end] of data.hex) {
    for (let index = start; index < end; index++) {
      const digit = hexDigit(source[index]!)
      if (digit < 0) continue
      if (high < 0) high = digit
      else {
        out[at++] = (high << 4) | digit
        high = -1
      }
    }
  }
  return out.subarray(0, at)
}

const u16 = (bytes: Uint8Array, at: number): number => bytes[at]! | (bytes[at + 1]! << 8)
const u32 = (bytes: Uint8Array, at: number): number =>
  (u16(bytes, at) | (u16(bytes, at + 2) << 16)) >>> 0

/** a device-independent bitmap gets the file header that makes it a .bmp */
function bmpOf(dib: Uint8Array): Uint8Array | undefined {
  if (dib.length < 40) return undefined
  const headerSize = u32(dib, 0)
  if (headerSize < 12 || headerSize > dib.length) return undefined
  let palette = 0
  if (headerSize >= 40) {
    const bitCount = u16(dib, 14)
    const used = u32(dib, 32)
    const compression = u32(dib, 16)
    palette = (used > 0 ? used : bitCount <= 8 ? 1 << bitCount : 0) * 4
    if (compression === 3 && headerSize === 40) palette += 12
  }
  const offset = 14 + headerSize + palette
  if (offset > 14 + dib.length) return undefined
  const out = new Uint8Array(14 + dib.length)
  const view = new DataView(out.buffer)
  out[0] = 0x42
  out[1] = 0x4d
  view.setUint32(2, out.length, true)
  view.setUint32(10, offset, true)
  out.set(dib, 14)
  return out
}

/** a bare metafile carries no size, so readers need the placeable header in front */
function placeableWmf(wmf: Uint8Array, widthTwips: number, heightTwips: number): Uint8Array {
  if (wmf.length >= 4 && u32(wmf, 0) === PLACEABLE_KEY) return wmf
  let unitsPerInch = 1440
  let width = widthTwips
  let height = heightTwips
  while (width > 32000 || height > 32000) {
    width = Math.round(width / 2)
    height = Math.round(height / 2)
    unitsPerInch = Math.round(unitsPerInch / 2)
  }
  const out = new Uint8Array(22 + wmf.length)
  const view = new DataView(out.buffer)
  view.setUint32(0, PLACEABLE_KEY, true)
  view.setInt16(10, width, true)
  view.setInt16(12, height, true)
  view.setUint16(14, unitsPerInch, true)
  let checksum = 0
  for (let at = 0; at < 20; at += 2) checksum ^= view.getUint16(at, true)
  view.setUint16(20, checksum, true)
  out.set(wmf, 22)
  return out
}

function pngSize(bytes: Uint8Array): { width: number; height: number } | undefined {
  if (bytes.length < 24 || bytes[0] !== 0x89 || bytes[1] !== 0x50) return undefined
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  return { width: view.getUint32(16), height: view.getUint32(20) }
}

function jpegSize(bytes: Uint8Array): { width: number; height: number } | undefined {
  let at = 2
  while (at + 9 < bytes.length && bytes[at] === 0xff) {
    const marker = bytes[at + 1]!
    const length = (bytes[at + 2]! << 8) | bytes[at + 3]!
    const frame = marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8
    if (frame && marker !== 0xcc)
      return {
        height: (bytes[at + 5]! << 8) | bytes[at + 6]!,
        width: (bytes[at + 7]! << 8) | bytes[at + 8]!,
      }
    if (length < 2) break
    at += 2 + length
  }
  return undefined
}

function sizeOf(
  data: PictData,
  mediaType: PictureMediaType,
  bytes: Uint8Array,
): { width: number; height: number } {
  const { picwgoal, pichgoal, picw, pich } = data.values
  const scaleX = (data.values.picscalex || 100) / 100
  const scaleY = (data.values.picscaley || 100) / 100
  let width: number
  let height: number
  if (picwgoal && pichgoal && picwgoal > 0 && pichgoal > 0) {
    width = picwgoal
    height = pichgoal
  } else if (picw && pich && picw > 0 && pich > 0) {
    // metafile extents are hundredths of a millimetre, bitmap ones are pixels at 96 dpi
    const unit = mediaType === 'image/x-wmf' || mediaType === 'image/x-emf' ? 1440 / 2540 : 15
    width = picw * unit
    height = pich * unit
  } else {
    const pixels =
      mediaType === 'image/png'
        ? pngSize(bytes)
        : mediaType === 'image/jpeg'
          ? jpegSize(bytes)
          : undefined
    width = pixels ? pixels.width * 15 : DEFAULT_TWIPS
    height = pixels ? pixels.height * 15 : DEFAULT_TWIPS
  }
  width *= scaleX
  height *= scaleY
  const shrink = Math.min(1, MAX_TWIPS / width, MAX_TWIPS / height)
  return {
    width: Math.max(1, Math.round(width * shrink)),
    height: Math.max(1, Math.round(height * shrink)),
  }
}

/** the picture, or the warning that says why it was left out */
export function pictureOf(data: PictData, source: Uint8Array): PictureDraft | string {
  const mediaType = data.kind === undefined ? undefined : MEDIA_TYPES[data.kind]
  if (!mediaType) return 'a picture in a format that cannot be converted was left out'
  let bytes = pictureBytes(data, source)
  if (bytes.length === 0) return 'an empty picture was left out'
  const size = sizeOf(data, mediaType, bytes)
  if (mediaType === 'image/bmp') {
    const bmp = bmpOf(bytes)
    if (!bmp) return 'a bitmap picture that could not be read was left out'
    bytes = bmp
  } else if (mediaType === 'image/x-wmf') {
    bytes = placeableWmf(bytes, size.width, size.height)
  } else if (mediaType === 'image/png' && !pngSize(bytes)) {
    return 'a picture that could not be read was left out'
  }
  return { mediaType, bytes, widthTwips: size.width, heightTwips: size.height }
}
