import { tiffToDataUrlAsync } from '@genoffice/docx-engine'
import { pictureFileMime } from '../../shared/picture-files'
import { rememberPictureVector } from './picture-vectors'
import { SVG_FALLBACK_SCALE } from './svg-raster'

export type StoredPictureMime = 'image/png' | 'image/jpeg' | 'image/gif'

/** pictures the file does not hold as they are: read by the canvas, or the TIFF reader, and kept as PNG */
export const REDRAWN_PICTURE_MIMES = [
  'image/bmp',
  'image/webp',
  'image/tiff',
  'image/svg+xml',
] as const

const STORED = /^data:image\/(?:png|jpeg|gif);base64,/
const REDRAWN = /^data:(image\/(?:bmp|webp|tiff));base64,(.*)$/s
const SVG = /^data:image\/svg\+xml;base64,(.*)$/s
// a canvas wider or taller than this is refused by the browser, or comes back empty
const SVG_BITMAP_MAX_SIDE = 4096

function bytesOf(base64: string): Uint8Array | null {
  try {
    return Uint8Array.from(atob(base64), (ch) => ch.charCodeAt(0))
  } catch {
    return null
  }
}

const dataUrlOf = (blob: Blob): Promise<string | null> =>
  new Promise((resolve) => {
    const reader = new FileReader()
    reader.onload = () => resolve(typeof reader.result === 'string' ? reader.result : null)
    reader.onerror = () => resolve(null)
    reader.readAsDataURL(blob)
  })

async function drawnAsPng(bytes: Uint8Array, mime: string): Promise<string | null> {
  let bitmap: ImageBitmap
  try {
    bitmap = await createImageBitmap(new Blob([bytes as BlobPart], { type: mime }))
  } catch {
    return null
  }
  try {
    const canvas = new OffscreenCanvas(bitmap.width, bitmap.height)
    const ctx = canvas.getContext('2d')
    if (!ctx) return null
    ctx.drawImage(bitmap, 0, 0)
    const blob = await canvas.convertToBlob({ type: 'image/png' })
    return blob.type === 'image/png' ? await dataUrlOf(blob) : null
  } catch {
    return null
  } finally {
    bitmap.close()
  }
}

export interface StorablePicture {
  /** PNG, JPEG or GIF: the bytes the save writes */
  dataUrl: string
  /** the SVG those bytes were drawn from, shown and saved with them */
  vectorUrl?: string
  /** the size an SVG states, where its bitmap holds more pixels than that */
  shown?: { width: number; height: number }
}

async function svgPicture(base64: string): Promise<StorablePicture | null> {
  const vectorUrl = `data:image/svg+xml;base64,${base64}`
  try {
    const image = new Image()
    image.src = vectorUrl
    await image.decode()
    const shown = { width: image.naturalWidth, height: image.naturalHeight }
    if (!(shown.width > 0 && shown.height > 0)) return null
    const scale = Math.min(
      SVG_FALLBACK_SCALE,
      SVG_BITMAP_MAX_SIDE / Math.max(shown.width, shown.height),
    )
    const canvas = document.createElement('canvas')
    canvas.width = Math.max(1, Math.round(shown.width * scale))
    canvas.height = Math.max(1, Math.round(shown.height * scale))
    const ctx = canvas.getContext('2d')
    if (!ctx) return null
    ctx.drawImage(image, 0, 0, canvas.width, canvas.height)
    const dataUrl = canvas.toDataURL('image/png')
    if (!STORED.test(dataUrl)) return null
    rememberPictureVector(dataUrl.slice(dataUrl.indexOf(',') + 1), base64)
    return { dataUrl, vectorUrl, shown }
  } catch {
    return null
  }
}

/**
 * A picture in a form the save can write: PNG, JPEG and GIF as they are; BMP, WebP and
 * TIFF drawn again as PNG; an SVG as the PNG drawn from it, with the SVG kept next to it.
 * Null for anything else, or bytes that cannot be read.
 */
export async function storablePicture(dataUrl: string): Promise<StorablePicture | null> {
  if (STORED.test(dataUrl)) return { dataUrl }
  const svg = SVG.exec(dataUrl)
  if (svg) return svgPicture(svg[1])
  const m = REDRAWN.exec(dataUrl)
  const bytes = m && bytesOf(m[2])
  if (!m || !bytes) return null
  const png =
    m[1] === 'image/tiff'
      ? await tiffToDataUrlAsync(bytes).catch(() => null)
      : await drawnAsPng(bytes, m[1])
  return png && STORED.test(png) ? { dataUrl: png } : null
}

/**
 * The image type of a file or clipboard blob: the one it states, else the one its
 * name's extension stands for (Windows types only the extensions its registry knows).
 */
export function imageFileMime(file: { type: string; name?: string }): string | null {
  if (file.type) return file.type.startsWith('image/') ? file.type : null
  return file.name ? pictureFileMime(file.name) : null
}

/** an image file as a data URL of the type imageFileMime gives it; null for any other file */
export async function imageFileUrl(file: Blob & { name?: string }): Promise<string | null> {
  const mime = imageFileMime(file)
  const url = mime && (await dataUrlOf(file))
  return url ? `data:${mime};base64,${url.slice(url.indexOf(',') + 1)}` : null
}
