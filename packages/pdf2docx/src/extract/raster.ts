/**
 * Picks the encoding a raster is embedded with. Everything PDFium renders
 * for the document (a page's painted background, a re-rendered photo, a
 * vector region) used to be a lossless PNG: a photographic page is a few
 * megabytes that way, and a 15 MB report of photo pages became a 120 MB
 * .docx. An opaque raster is also encoded as JPEG (the wasm core's encoder)
 * and the JPEG is kept when it is at most half the PNG: photos and painted
 * backgrounds shrink several times over, while flat artwork, whose PNG is
 * already small and which JPEG would blur at its edges, stays PNG.
 */
import { encodeJpeg } from '../../../core-wasm/src/jpeg'
import { encodeRgbaPng } from './png'

/** JPEG quality: no visible loss on photos and soft backgrounds */
export const JPEG_QUALITY = 85
/** smaller rasters stay PNG: a few KB either way */
const JPEG_MIN_PIXELS = 64 * 64
/** the JPEG must be at most this share of the PNG to be kept */
const JPEG_MAX_SHARE = 0.5

export interface EncodedRaster {
  data: Uint8Array
  mime: 'image/png' | 'image/jpeg'
}

function isOpaque(rgba: Uint8Array): boolean {
  for (let i = 3; i < rgba.length; i += 4) if (rgba[i] !== 255) return false
  return true
}

/** the JPEG of an opaque raster when it beats `png` by enough, else null */
export function jpegIfSmaller(
  rgba: Uint8Array,
  width: number,
  height: number,
  png: Uint8Array,
): Uint8Array | null {
  if (width * height < JPEG_MIN_PIXELS || !isOpaque(rgba)) return null
  const jpeg = encodeJpeg(rgba, width, height, JPEG_QUALITY)
  return jpeg !== null && jpeg.length <= png.length * JPEG_MAX_SHARE ? jpeg : null
}

/** RGBA8 pixels as the smaller of PNG and (opaque only) JPEG */
export function encodeRaster(rgba: Uint8Array, width: number, height: number): EncodedRaster {
  const png = encodeRgbaPng(rgba, width, height)
  const jpeg = jpegIfSmaller(rgba, width, height, png)
  return jpeg ? { data: jpeg, mime: 'image/jpeg' } : { data: png, mime: 'image/png' }
}
