import { encodeRgbaPng } from '@genoffice/pdf2docx/png'

/**
 * Pixels in and out of PDFium for image edits, in the page: a PNG of a
 * rendered BGRA bitmap, and a picture (PNG, JPEG, …) decoded to straight-alpha
 * BGRA with the browser's own decoder.
 */

/** a PDFium BGRA bitmap (rows packed, no stride padding) as PNG bytes */
export function bgraToPng(bgra: Uint8Array, width: number, height: number): Uint8Array {
  const rgba = new Uint8Array(width * height * 4)
  for (let i = 0; i < rgba.length; i += 4) {
    rgba[i] = bgra[i + 2]!
    rgba[i + 1] = bgra[i + 1]!
    rgba[i + 2] = bgra[i]!
    rgba[i + 3] = bgra[i + 3]!
  }
  return encodeRgbaPng(rgba, width, height)
}

/** decode a picture to straight-alpha BGRA (PDFium splits alpha into an SMask itself) */
export async function decodeToBgra(
  bytes: Uint8Array,
): Promise<{ width: number; height: number; bgra: Uint8Array }> {
  if (typeof createImageBitmap !== 'function' || typeof OffscreenCanvas !== 'function')
    throw new Error('this browser cannot decode pictures')
  const bitmap = await createImageBitmap(new Blob([bytes as BlobPart]), {
    premultiplyAlpha: 'none',
    colorSpaceConversion: 'none',
  })
  try {
    const { width, height } = bitmap
    if (!width || !height) throw new Error('could not decode the image data')
    const canvas = new OffscreenCanvas(width, height)
    const ctx = canvas.getContext('2d')
    if (!ctx) throw new Error('could not decode the image data')
    ctx.drawImage(bitmap, 0, 0)
    // getImageData is straight (not premultiplied) RGBA
    const rgba = ctx.getImageData(0, 0, width, height).data
    const bgra = new Uint8Array(rgba.length)
    for (let i = 0; i < rgba.length; i += 4) {
      bgra[i] = rgba[i + 2]!
      bgra[i + 1] = rgba[i + 1]!
      bgra[i + 2] = rgba[i]!
      bgra[i + 3] = rgba[i + 3]!
    }
    return { width, height, bgra }
  } finally {
    bitmap.close()
  }
}
