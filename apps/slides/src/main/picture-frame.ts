import { gunzipSync } from 'node:zlib'
import { imageSizeFromBytes, type ImageDpi } from '@genoffice/pptx-render'
import { MAX_METAFILE_GUNZIP_BYTES } from './metafile-fonts'
import type { Size } from './video-size'

/** PowerPoint for Mac lays untagged bitmaps out at 2 px per point; Windows at 96 dpi. */
export const DEFAULT_PICTURE_DPI = process.platform === 'darwin' ? 144 : 96

const EMU_PER_PT = 12700
/** Measured cap: every oversize landscape picture came in exactly 8.5 in wide. */
const OVERSIZE_FIT_WIDTH_EMU = 612 * EMU_PER_PT

const MAX_THUMB_SOURCE_PIXELS = 40_000_000

/**
 * A fetched picture may be decoded whole for a thumbnail: its header names a size within
 * the limit. Only PNG and JPEG have one read here, which is all a buffer decodes as.
 */
export function thumbSourceFits(bytes: Uint8Array): boolean {
  const px = imageSizeFromBytes(bytes)
  return !!px && px.w * px.h <= MAX_THUMB_SOURCE_PIXELS
}

export interface Frame {
  x: number
  y: number
  cx: number
  cy: number
}

export interface PictureFrameOptions {
  /** Anchor to center on instead of the slide center (drop point). */
  center?: { x: number; y: number }
  /** Smaller side is grown towards this, aspect preserved, never past the fit box. */
  minEmu?: number
}

/**
 * PowerPoint placement for an inserted picture: physical size from the pixel grid
 * and the declared dpi, shrunk (never enlarged) to fit min(8.5 in, slide width) by
 * slide height. PowerPoint's oversize placement follows no rule we could measure,
 * so we center on the slide (or the drop point) either way.
 */
export function pictureFrame(
  slide: Size,
  naturalPx: Size | null,
  dpi: ImageDpi | undefined,
  fallbackDpi = DEFAULT_PICTURE_DPI,
  { center, minEmu = 0 }: PictureFrameOptions = {},
): Frame {
  const boxW = Math.min(slide.width, OVERSIZE_FIT_WIDTH_EMU)
  const known = naturalPx !== null && naturalPx.width > 0 && naturalPx.height > 0
  const w = known ? (naturalPx.width / (dpi?.x ?? fallbackDpi)) * 72 * EMU_PER_PT : boxW
  const h = known ? (naturalPx.height / (dpi?.y ?? fallbackDpi)) * 72 * EMU_PER_PT : (boxW * 3) / 4
  const fit = Math.min(boxW / w, slide.height / h)
  let scale = Math.min(1, fit)
  const smaller = Math.min(w, h) * scale
  if (smaller < minEmu) scale = Math.min(fit, (scale * minEmu) / smaller)
  const cx = Math.round(w * scale)
  const cy = Math.round(h * scale)
  const c = center ?? { x: slide.width / 2, y: slide.height / 2 }
  return { x: Math.round(c.x - cx / 2), y: Math.round(c.y - cy / 2), cx, cy }
}

/**
 * The picture's own proportions read from its image part: the pixel grid of a PNG or
 * JPEG, the frame of an EMF, the bounding box of a placeable WMF (either may be gzipped).
 * `decode` measures what the headers above do not cover; null when nothing can.
 */
export function pictureNaturalSize(
  bytes: Uint8Array | null | undefined,
  decode?: (bytes: Uint8Array) => Size | null,
): Size | null {
  if (!bytes?.length) return null
  let b = bytes
  if (b.length > 2 && b[0] === 0x1f && b[1] === 0x8b) {
    try {
      b = new Uint8Array(gunzipSync(b, { maxOutputLength: MAX_METAFILE_GUNZIP_BYTES }))
    } catch {
      return null
    }
  }
  const sized = (width: number, height: number): Size | null =>
    width > 0 && height > 0 ? { width, height } : null
  const px = imageSizeFromBytes(b)
  if (px) return sized(px.w, px.h)
  const view = new DataView(b.buffer, b.byteOffset, b.byteLength)
  // EMR_HEADER: rclBounds at 8, rclFrame (0.01 mm) at 24, " EMF" at 40
  if (b.length >= 44 && view.getUint32(0, true) === 1 && view.getUint32(40, true) === 0x464d4520) {
    const box = (at: number) =>
      sized(
        view.getInt32(at + 8, true) - view.getInt32(at, true),
        view.getInt32(at + 12, true) - view.getInt32(at + 4, true),
      )
    return box(24) ?? box(8)
  }
  // placeable WMF: key, handle, then the bounding box as four int16
  if (b.length >= 22 && view.getUint32(0, true) === 0x9ac6cdd7) {
    return sized(
      view.getInt16(10, true) - view.getInt16(6, true),
      view.getInt16(12, true) - view.getInt16(8, true),
    )
  }
  return decode?.(b) ?? null
}
