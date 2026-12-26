import type { PictureReader } from './drawio'

const MAX_SIDE = 1024

/**
 * A picture a diagram file holds as a bitmap that fills its cell: fitted inside the cell and set
 * to the side its style names, the rest left clear. One that already has the cell's shape, or
 * is stretched to it, is kept as it is; a drawing (SVG) is always turned into a bitmap.
 */
export const readPicture: PictureReader = async (src, cell) => {
  const image = new Image()
  await new Promise<void>((resolve, reject) => {
    image.onload = () => resolve()
    image.onerror = () => reject(new Error('Invalid image'))
    image.src = src
  })
  if (!(cell.width > 0 && cell.height > 0)) return
  // a drawing without a size of its own takes its cell's
  const width = image.naturalWidth || cell.width
  const height = image.naturalHeight || cell.height
  const drawing = src.startsWith('data:image/svg')
  const fit = Math.min(cell.width / width, cell.height / height)
  const shown = cell.stretch
    ? { width: cell.width, height: cell.height }
    : { width: width * fit, height: height * fit }
  const fills = shown.width > cell.width - 0.5 && shown.height > cell.height - 0.5
  if (fills && !drawing) return src
  // the picture at its own size where that fits the limit; a drawing at twice its cell's
  const scale = Math.min(
    drawing ? Math.max(2, 1 / fit) : 1 / fit,
    MAX_SIDE / Math.max(cell.width, cell.height),
  )
  const canvas = document.createElement('canvas')
  canvas.width = Math.max(1, Math.round(cell.width * scale))
  canvas.height = Math.max(1, Math.round(cell.height * scale))
  canvas
    .getContext('2d')!
    .drawImage(
      image,
      (cell.width - shown.width) * cell.alignX * scale,
      (cell.height - shown.height) * cell.alignY * scale,
      shown.width * scale,
      shown.height * scale,
    )
  return canvas.toDataURL('image/png')
}
