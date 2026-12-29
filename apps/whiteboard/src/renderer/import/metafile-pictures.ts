import type { MetafilePicture } from '../../shared/api'

const LARGEST = 2048

/** The metafile pictures of a Visio drawing as PNGs; one that cannot be drawn is left out. */
export async function drawMetafiles(
  pictures: MetafilePicture[],
): Promise<{ key: string; dataUrl: string }[]> {
  // a converter of 200 KB that only a drawing with such pictures needs
  const { metafileToDataUrl } = await import('@genoffice/docx-engine/metafile')
  const drawn: { key: string; dataUrl: string }[] = []
  for (const { key, mime, bytes, width, height } of pictures) {
    // twice the size it is shown at stays sharp when the board is zoomed in
    const side = Math.min(LARGEST, Math.max(64, Math.ceil(Math.max(width, height) * 2)))
    const dataUrl = await metafileToDataUrl(bytes, mime, { maxSidePx: side })
    if (dataUrl?.startsWith('data:image/png;base64,')) drawn.push({ key, dataUrl })
  }
  return drawn
}
