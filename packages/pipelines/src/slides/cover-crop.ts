/**
 * Crop fractions that make an image fill a target frame without distortion
 * (CSS object-fit: cover): the image is scaled uniformly until it covers the
 * frame and the overflow on the long axis is cropped, evenly on both sides
 * unless a focus says which part stays in view (CSS object-position: 0 keeps
 * the left/top edge, 1 the right/bottom edge).
 * Returns null when no crop is needed (aspect ratios already match within 1%)
 * or when any dimension is unusable.
 */
export function coverCropFractions(
  imageW: number,
  imageH: number,
  frameW: number,
  frameH: number,
  focus: { x: number; y: number } = { x: 0.5, y: 0.5 },
): { l: number; t: number; r: number; b: number } | null {
  if (!(imageW > 0) || !(imageH > 0) || !(frameW > 0) || !(frameH > 0)) return null
  const imageAspect = imageW / imageH
  const frameAspect = frameW / frameH
  // compare relative to the larger aspect ratio so the "already matches" tolerance
  // is symmetric for wide vs. tall frames
  if (Math.abs(imageAspect - frameAspect) / Math.max(imageAspect, frameAspect) < 0.01) return null
  if (imageAspect > frameAspect) {
    const crop = 1 - frameAspect / imageAspect
    return { l: crop * focus.x, t: 0, r: crop * (1 - focus.x), b: 0 }
  }
  const crop = 1 - imageAspect / frameAspect
  return { l: 0, t: crop * focus.y, r: 0, b: crop * (1 - focus.y) }
}
