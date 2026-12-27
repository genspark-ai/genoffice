import { inflateSync } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import { cutPixels, exifTurned, bitmapPixels, pngOf } from '../src/main/bitmap'

function bmp(
  width: number,
  height: number,
  bits: 24 | 32 | 8,
  rows: number[][],
  palette: number[][] = [],
) {
  const stride = Math.ceil((width * bits) / 32) * 4
  const offset = 54 + palette.length * 4
  const bytes = new Uint8Array(offset + stride * height)
  const view = new DataView(bytes.buffer)
  bytes.set([0x42, 0x4d])
  view.setUint32(10, offset, true)
  view.setUint32(14, 40, true)
  view.setInt32(18, width, true)
  view.setInt32(22, height, true)
  view.setUint16(26, 1, true)
  view.setUint16(28, bits, true)
  view.setUint32(46, palette.length, true)
  palette.forEach((colour, i) => bytes.set(colour, 54 + i * 4))
  // bottom row first, as the format keeps them
  rows.forEach((row, y) => bytes.set(row, offset + (height - 1 - y) * stride))
  return bytes
}
const RED = [0, 0, 255]
const BLUE = [255, 0, 0]

describe('bitmapPixels', () => {
  it('reads a 24-bit bitmap top row first, as red, green, blue', () => {
    const pixels = bitmapPixels(
      bmp(2, 2, 24, [
        [...RED, ...BLUE],
        [...BLUE, ...RED],
      ]),
      2,
      2,
    )
    expect(pixels).toMatchObject({ width: 2, height: 2, opaque: true })
    expect([...pixels!.rgba]).toEqual([
      255, 0, 0, 255, 0, 0, 255, 255, 0, 0, 255, 255, 255, 0, 0, 255,
    ])
  })

  it('scales a bitmap down by a whole factor to about the size asked for', () => {
    const row = [...RED, ...RED, ...BLUE, ...BLUE]
    const pixels = bitmapPixels(bmp(4, 4, 24, [row, row, row, row]), 2, 2)
    expect(pixels).toMatchObject({ width: 2, height: 2 })
    expect([...pixels!.rgba.slice(0, 8)]).toEqual([255, 0, 0, 255, 0, 0, 255, 255])
  })

  it('reads a palette bitmap, and a 32-bit one whose fourth byte was left empty as a picture', () => {
    const indexed = bitmapPixels(
      bmp(
        2,
        1,
        8,
        [[1, 0]],
        [
          [...BLUE, 0],
          [...RED, 0],
        ],
      ),
      2,
      1,
    )
    expect([...indexed!.rgba]).toEqual([255, 0, 0, 255, 0, 0, 255, 255])
    const wide = bitmapPixels(bmp(1, 1, 32, [[...RED, 0]]), 1, 1)
    expect(wide).toMatchObject({ opaque: true })
    expect([...wide!.rgba]).toEqual([255, 0, 0, 255])
  })

  it('leaves what it cannot read alone', () => {
    expect(bitmapPixels(new Uint8Array(10), 1, 1)).toBeUndefined()
    const cut = bmp(2, 2, 24, [
      [...RED, ...BLUE],
      [...BLUE, ...RED],
    ]).slice(0, 60)
    expect(bitmapPixels(cut, 2, 2)).toBeUndefined()
  })
})

describe('pngOf', () => {
  it('writes the pixels as an RGB picture', () => {
    const png = Buffer.from(
      pngOf({
        width: 2,
        height: 1,
        opaque: true,
        rgba: Uint8Array.from([255, 0, 0, 255, 0, 0, 255, 255]),
      }),
    )
    expect(png.subarray(1, 4).toString('latin1')).toBe('PNG')
    expect(png.readUInt32BE(16)).toBe(2)
    expect(png.readUInt32BE(20)).toBe(1)
    expect(png[25]).toBe(2)
    const length = png.readUInt32BE(33)
    expect([...inflateSync(png.subarray(41, 41 + length))]).toEqual([0, 255, 0, 0, 0, 0, 255])
  })
})

describe('exifTurned', () => {
  const jpeg = (orientation: number, little: boolean) => {
    const tiff = little
      ? [0x49, 0x49, 0x2a, 0, 8, 0, 0, 0, 1, 0, 0x12, 0x01, 3, 0, 1, 0, 0, 0, orientation, 0, 0, 0]
      : [0x4d, 0x4d, 0, 0x2a, 0, 0, 0, 8, 0, 1, 0x01, 0x12, 0, 3, 0, 0, 0, 1, 0, orientation, 0, 0]
    const app1 = [0x45, 0x78, 0x69, 0x66, 0, 0, ...tiff]
    return new Uint8Array([0xff, 0xd8, 0xff, 0xe1, 0, app1.length + 2, ...app1, 0xff, 0xda, 0, 2])
  }

  it('tells a photograph kept sideways from one kept upright', () => {
    expect(exifTurned(jpeg(6, true))).toBe(true)
    expect(exifTurned(jpeg(3, false))).toBe(true)
    expect(exifTurned(jpeg(1, true))).toBe(false)
    expect(exifTurned(new Uint8Array([0xff, 0xd8, 0xff, 0xda, 0, 2]))).toBe(false)
    expect(exifTurned(new Uint8Array([0x89, 0x50, 0x4e, 0x47]))).toBe(false)
    expect(exifTurned(jpeg(6, true).subarray(0, 20))).toBe(false)
  })
})

describe('cutPixels', () => {
  it('keeps the part of a picture given as shares of it', () => {
    const rgba = new Uint8Array(4 * 4 * 4)
    for (let i = 0; i < 16; i++) rgba.set([i, 0, 0, 255], i * 4)
    const part = cutPixels(
      { width: 4, height: 4, rgba, opaque: true },
      { left: 0.25, top: 0.5, width: 0.5, height: 0.25 },
    )
    expect(part).toMatchObject({ width: 2, height: 1, opaque: true })
    expect([part.rgba[0], part.rgba[4]]).toEqual([9, 10])
  })
})
