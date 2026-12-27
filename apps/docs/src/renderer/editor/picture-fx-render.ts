import {
  buildSpec,
  Img,
  renderPicture,
  type FrameInfo,
  type PictureFormat,
} from '@genoffice/docx-engine/picture-fx'

export interface PictureFxRequest {
  /** the picture, already decoded at the size the render needs */
  bitmap: ImageBitmap
  format: PictureFormat
  frame: FrameInfo
  scheme: Record<string, string>
  /** apply the a14 corrections and artistic effects (the bitmap is the original picture) */
  withImgEffects: boolean
  /** device px per CSS px */
  scale: number
}

export interface PictureFxResult {
  width: number
  height: number
  /** top-left of the bitmap from the picture's centre, CSS px */
  offX: number
  offY: number
  pixels: Uint8ClampedArray<ArrayBuffer>
}

const EMU_PER_CSS_PX = 9525

/** draws a picture with its formatting; runs in the picture worker or, without one, inline */
export function renderPictureFx(req: PictureFxRequest): PictureFxResult {
  const { bitmap } = req
  const canvas = new OffscreenCanvas(bitmap.width, bitmap.height)
  const ctx = canvas.getContext('2d', { willReadFrequently: true })
  if (!ctx) throw new Error('no 2d context')
  ctx.drawImage(bitmap, 0, 0)
  const data = ctx.getImageData(0, 0, bitmap.width, bitmap.height).data
  const src = Img.fromRgba8(bitmap.width, bitmap.height, data)
  const spec = buildSpec(src, req.format, req.frame, req.scheme, {
    withImgEffects: req.withImgEffects,
  })
  const r = renderPicture(spec, req.scale / EMU_PER_CSS_PX)
  return {
    width: r.img.w,
    height: r.img.h,
    offX: r.offX / req.scale,
    offY: r.offY / req.scale,
    pixels: r.img.toRgba8() as Uint8ClampedArray<ArrayBuffer>,
  }
}
