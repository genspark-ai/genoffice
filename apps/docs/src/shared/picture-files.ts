/**
 * The picture files Insert > Picture, a drop and a linked picture read: PNG, JPEG and GIF
 * go into the document as they are; the rest are drawn again as PNG, an SVG next to its PNG.
 */
export const PICTURE_FILE_MIME = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  svg: 'image/svg+xml',
} as const

export type PictureFileMime = (typeof PICTURE_FILE_MIME)[keyof typeof PICTURE_FILE_MIME]

export function pictureFileMime(name: string): PictureFileMime | null {
  const ext = /\.([a-z0-9]+)$/i.exec(name)?.[1]?.toLowerCase() ?? ''
  return Object.hasOwn(PICTURE_FILE_MIME, ext)
    ? PICTURE_FILE_MIME[ext as keyof typeof PICTURE_FILE_MIME]
    : null
}
