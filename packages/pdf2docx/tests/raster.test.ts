import { describe, expect, it } from 'vitest'
import { encodeJpeg } from '../../core-wasm/src/jpeg'
import { encodeRaster } from '../src/extract/raster'

/** width and height from a JPEG's SOF0 segment */
function jpegSize(jpeg: Uint8Array): { width: number; height: number; components: number } {
  let i = 2
  while (i < jpeg.length) {
    const marker = jpeg[i + 1]!
    const len = (jpeg[i + 2]! << 8) | jpeg[i + 3]!
    if (marker === 0xc0) {
      return {
        height: (jpeg[i + 5]! << 8) | jpeg[i + 6]!,
        width: (jpeg[i + 7]! << 8) | jpeg[i + 8]!,
        components: jpeg[i + 9]!,
      }
    }
    i += 2 + len
  }
  throw new Error('no SOF0')
}

/** smooth colour fields with grain: what a photograph compresses like */
function photo(w: number, h: number, alpha = 255): Uint8Array {
  const rgba = new Uint8Array(w * h * 4)
  let s = 7
  const rnd = () => (s = (s * 1103515245 + 12345) >>> 0) / 2 ** 32
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const i = (y * w + x) * 4
      const n = (rnd() - 0.5) * 24
      rgba[i] = 128 + 80 * Math.sin(x / 23) + n
      rgba[i + 1] = 110 + 70 * Math.cos(y / 31) + n
      rgba[i + 2] = 90 + 60 * Math.sin((x + y) / 41) + n
      rgba[i + 3] = alpha
    }
  }
  return rgba
}

/** a few flat colour bands: artwork */
function flat(w: number, h: number): Uint8Array {
  const rgba = new Uint8Array(w * h * 4)
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const i = (y * w + x) * 4
      const band = Math.floor((x * 4) / w)
      rgba.set([band * 60, 40, 200 - band * 40, 255], i)
    }
  }
  return rgba
}

describe('raster encoding', () => {
  it('writes a baseline JPEG every decoder reads: colour 4:2:0, or one grey component', () => {
    const colour = encodeJpeg(photo(37, 21), 37, 21)!
    expect([...colour.subarray(0, 2)]).toEqual([0xff, 0xd8])
    expect([...colour.subarray(-2)]).toEqual([0xff, 0xd9])
    expect(jpegSize(colour)).toEqual({ width: 37, height: 21, components: 3 })
    const greyPx = photo(16, 9).map((v, i) => (i % 4 === 3 ? 255 : 100))
    expect(jpegSize(encodeJpeg(greyPx, 16, 9)!)).toEqual({ width: 16, height: 9, components: 1 })
    // a buffer too short for the image is refused
    expect(encodeJpeg(new Uint8Array(10), 16, 9)).toBeNull()
  })

  it('keeps a photographic raster as JPEG, many times smaller than its PNG', () => {
    const px = photo(400, 300)
    const encoded = encodeRaster(px, 400, 300)
    expect(encoded.mime).toBe('image/jpeg')
    expect(jpegSize(encoded.data)).toMatchObject({ width: 400, height: 300 })
    expect(encoded.data.length).toBeLessThan(400 * 300 * 4 * 0.15)
  })

  it('keeps flat artwork, see-through pixels and tiny rasters as PNG', () => {
    expect(encodeRaster(flat(400, 300), 400, 300).mime).toBe('image/png')
    expect(encodeRaster(photo(400, 300, 200), 400, 300).mime).toBe('image/png')
    expect(encodeRaster(photo(20, 20), 20, 20).mime).toBe('image/png')
  })
})
