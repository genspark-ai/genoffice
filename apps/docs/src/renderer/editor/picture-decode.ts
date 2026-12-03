import { tiffToDataUrlAsync } from '@genoffice/docx-engine'

export type StoredPictureMime = 'image/png' | 'image/jpeg' | 'image/gif'

/** pictures the file does not hold as they are: read by the canvas, or the TIFF reader, and kept as PNG */
export const REDRAWN_PICTURE_MIMES = ['image/bmp', 'image/webp', 'image/tiff'] as const

const STORED = /^data:image\/(?:png|jpeg|gif);base64,/
const REDRAWN = /^data:(image\/(?:bmp|webp|tiff));base64,(.*)$/s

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

/**
 * A picture as a data URL the save can write: PNG, JPEG and GIF as they are; BMP, WebP and
 * TIFF drawn again as PNG. Null for anything else, or bytes that cannot be read.
 */
export async function storablePictureUrl(dataUrl: string): Promise<string | null> {
  if (STORED.test(dataUrl)) return dataUrl
  const m = REDRAWN.exec(dataUrl)
  const bytes = m && bytesOf(m[2])
  if (!m || !bytes) return null
  const png =
    m[1] === 'image/tiff'
      ? await tiffToDataUrlAsync(bytes).catch(() => null)
      : await drawnAsPng(bytes, m[1])
  return png && STORED.test(png) ? png : null
}
