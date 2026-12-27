/**
 * How far a picture's formatting reaches past its extent (wp:effectExtent):
 * It is recorded so the line or the wrap makes room for shadows, glows,
 * reflections, outlines and rotation.
 */
import { schemeColors } from './color'
import type { PictureFormat } from './format'
import { Img } from './render/img'
import { renderPicture } from './render/render'
import { buildSpec, type FrameInfo } from './render/spec'

export interface EffectExtent {
  /** EMU beyond each side of the extent */
  l: number
  t: number
  r: number
  b: number
}

const OPAQUE = Img.fromRgba8(2, 2, new Uint8ClampedArray(16).fill(255))
/** the size the bounds are measured at: enough for a few EMU of precision */
const MEASURE_PX = 160

export function pictureEffectExtent(format: PictureFormat, frame: FrameInfo): EffectExtent {
  if (!(frame.extW > 0) || !(frame.extH > 0)) return { l: 0, t: 0, r: 0, b: 0 }
  // the bounds do not depend on the picture's pixels, only on its box and formatting
  const k = MEASURE_PX / Math.max(frame.extW, frame.extH)
  const spec = buildSpec(OPAQUE, format, { ...frame, crop: undefined }, schemeColors(null), {
    withImgEffects: false,
  })
  const r = renderPicture(spec, k)
  const halfW = frame.extW / 2
  const halfH = frame.extH / 2
  const emu = (px: number) => Math.max(0, Math.round(px / k))
  return {
    l: emu(-r.offX - halfW * k),
    t: emu(-r.offY - halfH * k),
    r: emu(r.offX + r.img.w - halfW * k),
    b: emu(r.offY + r.img.h - halfH * k),
  }
}

/** writes wp:effectExtent into a drawing's XML (after wp:extent) */
export function writeEffectExtent(drawingXml: string, e: EffectExtent): string {
  const tag = `<wp:effectExtent l="${e.l}" t="${e.t}" r="${e.r}" b="${e.b}"/>`
  if (/<wp:effectExtent\b[^>]*\/>/.test(drawingXml))
    return drawingXml.replace(/<wp:effectExtent\b[^>]*\/>/, tag)
  return drawingXml.replace(/(<wp:extent\b[^>]*\/>)/, `$1${tag}`)
}
