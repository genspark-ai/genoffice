export interface PictureFrameSpec {
  x: number
  y: number
  w: number
  h: number
}

/** Centered on the slide at its own size, shrunk to fit; all in the slide's rendered pixels. */
export function fittedPictureFrame(
  natural: { width: number; height: number },
  slide: { widthPx: number; heightPx: number; scale: number },
): PictureFrameSpec {
  const width = Math.max(1, natural.width) * slide.scale
  const height = Math.max(1, natural.height) * slide.scale
  const fit = Math.min(1, slide.widthPx / width, slide.heightPx / height)
  const w = Math.max(1, Math.round(width * fit))
  const h = Math.max(1, Math.round(height * fit))
  return { x: Math.round((slide.widthPx - w) / 2), y: Math.round((slide.heightPx - h) / 2), w, h }
}
