import { deflateSync } from 'node:zlib'

export interface Pixels {
  width: number
  height: number
  /** four bytes a pixel, top row first */
  rgba: Uint8Array
  opaque: boolean
}

const MAX_PIXELS = 64 * 1024 * 1024

/**
 * An uncompressed Windows bitmap (what Visio keeps a pasted picture as), scaled down by a whole
 * factor to no more than about the size asked for. Anything else is not read.
 */
export function bitmapPixels(bytes: Uint8Array, wide: number, high: number): Pixels | undefined {
  if (bytes.length < 54 || bytes[0] !== 0x42 || bytes[1] !== 0x4d) return
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const offset = view.getUint32(10, true)
  const header = view.getUint32(14, true)
  if (header < 40) return
  const width = view.getInt32(18, true)
  const signed = view.getInt32(22, true)
  const height = Math.abs(signed)
  const bits = view.getUint16(28, true)
  const compression = view.getUint32(30, true)
  if (!(width > 0 && height > 0) || width * height > MAX_PIXELS) return
  if (![1, 4, 8, 24, 32].includes(bits)) return
  // 3 is the 32-bit layout with its channel masks spelt out; the usual masks are the plain order
  if (compression !== 0 && !(compression === 3 && bits === 32)) return
  const stride = Math.ceil((width * bits) / 32) * 4
  if (offset + stride * height > bytes.length) return
  const palette = 14 + header
  const colours = bits <= 8 ? view.getUint32(46, true) || 1 << bits : 0
  if (palette + colours * 4 > bytes.length) return
  // only the longer headers name a see-through channel; without one the fourth byte is padding
  const alpha = bits === 32 && header >= 56 && view.getUint32(66, true) !== 0

  const step = Math.max(
    1,
    Math.floor(Math.min(width / Math.max(1, wide), height / Math.max(1, high))),
  )
  const outWidth = Math.floor(width / step)
  const outHeight = Math.floor(height / step)
  const rgba = new Uint8Array(outWidth * outHeight * 4)
  const sum = new Float64Array(outWidth * 4)
  let opaque = true
  for (let y = 0; y < outHeight; y++) {
    sum.fill(0)
    for (let dy = 0; dy < step; dy++) {
      const row = y * step + dy
      const start = offset + (signed > 0 ? height - 1 - row : row) * stride
      for (let x = 0; x < outWidth * step; x++) {
        let r: number, g: number, b: number
        let a = 255
        if (bits >= 24) {
          const at = start + x * (bits / 8)
          b = bytes[at]
          g = bytes[at + 1]
          r = bytes[at + 2]
          if (alpha) a = bytes[at + 3]
        } else {
          const byte = bytes[start + ((x * bits) >> 3)]
          const index = (byte >> (8 - bits - ((x * bits) & 7))) & ((1 << bits) - 1)
          const at = palette + Math.min(index, colours - 1) * 4
          b = bytes[at]
          g = bytes[at + 1]
          r = bytes[at + 2]
        }
        const to = Math.floor(x / step) * 4
        sum[to] += r
        sum[to + 1] += g
        sum[to + 2] += b
        sum[to + 3] += a
      }
    }
    const area = step * step
    for (let i = 0; i < outWidth * 4; i++) rgba[y * outWidth * 4 + i] = Math.round(sum[i] / area)
    if (alpha)
      for (let x = 0; x < outWidth; x++) if (rgba[(y * outWidth + x) * 4 + 3] < 255) opaque = false
  }
  // a 32-bit bitmap whose fourth byte was never filled in is a picture, not a clear sheet
  if (!opaque && rgba.every((value, i) => i % 4 !== 3 || value === 0)) {
    for (let i = 3; i < rgba.length; i += 4) rgba[i] = 255
    opaque = true
  }
  return { width: outWidth, height: outHeight, rgba, opaque }
}

const CRC = new Uint32Array(256).map((_, n) => {
  let c = n
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
  return c >>> 0
})

function chunk(type: string, data: Uint8Array): Buffer {
  const body = Buffer.concat([Buffer.from(type, 'latin1'), data])
  let crc = 0xffffffff
  for (const byte of body) crc = CRC[(crc ^ byte) & 0xff] ^ (crc >>> 8)
  const out = Buffer.alloc(body.length + 8)
  out.writeUInt32BE(data.length, 0)
  body.copy(out, 4)
  out.writeUInt32BE((crc ^ 0xffffffff) >>> 0, body.length + 4)
  return out
}

export function pngOf({ width, height, rgba, opaque }: Pixels): Uint8Array {
  const each = opaque ? 3 : 4
  const raw = Buffer.alloc((width * each + 1) * height)
  for (let y = 0; y < height; y++) {
    const to = y * (width * each + 1) + 1
    for (let x = 0; x < width; x++) {
      const from = (y * width + x) * 4
      raw[to + x * each] = rgba[from]
      raw[to + x * each + 1] = rgba[from + 1]
      raw[to + x * each + 2] = rgba[from + 2]
      if (!opaque) raw[to + x * each + 3] = rgba[from + 3]
    }
  }
  const head = Buffer.alloc(13)
  head.writeUInt32BE(width, 0)
  head.writeUInt32BE(height, 4)
  head[8] = 8
  head[9] = opaque ? 2 : 6
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', head),
    chunk('IDAT', deflateSync(raw)),
    chunk('IEND', new Uint8Array(0)),
  ])
}

/** Whether a JPEG says to show its pixels turned or mirrored: a re-encoded copy would lose that. */
export function exifTurned(bytes: Uint8Array): boolean {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (bytes.length < 4 || view.getUint16(0) !== 0xffd8) return false
  for (let at = 2; at + 4 <= bytes.length;) {
    const marker = view.getUint16(at)
    const length = view.getUint16(at + 2)
    if (marker >> 8 !== 0xff || marker === 0xffda || length < 2) return false
    const tiff = at + 10
    const end = Math.min(bytes.length, at + 2 + length)
    if (marker === 0xffe1 && tiff + 8 <= end && view.getUint32(at + 4) === 0x45786966) {
      const little = view.getUint16(tiff) === 0x4949
      const ifd = tiff + view.getUint32(tiff + 4, little)
      if (ifd + 2 > end) return false
      const count = view.getUint16(ifd, little)
      for (let entry = ifd + 2, i = 0; i < count && entry + 12 <= end; i++, entry += 12)
        if (view.getUint16(entry, little) === 0x0112) return view.getUint16(entry + 8, little) > 1
      return false
    }
    at += 2 + length
  }
  return false
}

/**
 * How many pixels a PNG, JPEG or Windows bitmap states in its header: nothing for another
 * format, and no end of them for one of these whose size cannot be read.
 */
export function pixelCount(bytes: Uint8Array): number | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (bytes.length >= 4 && view.getUint32(0) === 0x89504e47)
    return bytes.length >= 24 ? view.getUint32(16) * view.getUint32(20) : Infinity
  if (bytes.length >= 2 && view.getUint16(0) === 0x424d)
    return bytes.length >= 26
      ? Math.abs(view.getInt32(18, true)) * Math.abs(view.getInt32(22, true))
      : Infinity
  if (bytes.length < 2 || view.getUint16(0) !== 0xffd8) return
  // the markers as a decoder finds them: past bytes that are none, and past the FF bytes before one
  for (let at = 2; at + 1 < bytes.length;) {
    if (bytes[at] !== 0xff || bytes[at + 1] === 0xff) {
      at++
      continue
    }
    const marker = bytes[at + 1]
    at += 2
    // a stuffed zero, and the markers that stand alone
    if (marker === 0 || marker === 1 || (marker >= 0xd0 && marker <= 0xd7)) continue
    if (marker === 0xd9 || marker === 0xda || at + 7 > bytes.length) break
    // a start of frame, which says the size; C4, C8 and CC are tables
    if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker))
      return view.getUint16(at + 3) * view.getUint16(at + 5)
    at += Math.max(2, view.getUint16(at))
  }
  return Infinity
}

/** The part of a picture given as shares of it from its top left. */
export function cutPixels(
  pixels: Pixels,
  part: { left: number; top: number; width: number; height: number },
): Pixels {
  const x = Math.min(pixels.width - 1, Math.max(0, Math.round(part.left * pixels.width)))
  const y = Math.min(pixels.height - 1, Math.max(0, Math.round(part.top * pixels.height)))
  const width = Math.max(1, Math.min(pixels.width - x, Math.round(part.width * pixels.width)))
  const height = Math.max(1, Math.min(pixels.height - y, Math.round(part.height * pixels.height)))
  const rgba = new Uint8Array(width * height * 4)
  for (let row = 0; row < height; row++) {
    const from = ((y + row) * pixels.width + x) * 4
    rgba.set(pixels.rgba.subarray(from, from + width * 4), row * width * 4)
  }
  return { width, height, rgba, opaque: pixels.opaque }
}
