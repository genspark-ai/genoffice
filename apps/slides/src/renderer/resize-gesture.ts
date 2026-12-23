/**
 * Pure geometry for Konva Transformer resize gestures (unit-tested in
 * tests/resize-gesture.test.ts — the interactive suites do not drive a
 * resize drag).
 *
 * During a resize the Transformer carries the pointer-driven scale on the
 * node group. When a live preview re-lays the content out at the new box
 * (single, unflipped selection), the scale is folded into the box at once
 * (Konva's recommended pattern for text nodes): a scale left sitting on the
 * group stretches every text run until the preview's rebased render lands,
 * which shows as a "bounce" — stronger the faster the drag.
 */

/** Fold only where the preview actually re-lays the content out. Multi-selection
 * (no live preview) and flipped shapes (preview disabled, offset back-calculated
 * at gesture end) keep Konva's scale, as before: folding there would freeze the
 * drawn content at its gesture-start size until release, and clobber the flip sign. */
export function canFoldGesture(livePreview: boolean, flipH: boolean, flipV: boolean): boolean {
  return livePreview && !flipH && !flipV
}

/** scale→size fold: the box center (the Konva position under the center pivot)
 * is invariant, and the ±1 flip sign stays on the node. */
export function foldGestureSize(
  w: number,
  h: number,
  scaleX: number,
  scaleY: number,
): { w: number; h: number; flipX: boolean; flipY: boolean } {
  return { w: w * Math.abs(scaleX), h: h * Math.abs(scaleY), flipX: scaleX < 0, flipY: scaleY < 0 }
}

/** Commit at gesture end: the gesture scale folds into the box. After per-event
 * folds the scale is ±1 and this returns the folded box unchanged; without folds
 * (multi-selection, flipped) the model size times the live scale is the committed one. */
export function commitGestureSize(
  w: number,
  h: number,
  scaleX: number,
  scaleY: number,
): {
  w: number
  h: number
} {
  return { w: w * Math.abs(scaleX), h: h * Math.abs(scaleY) }
}

/** Rebase the gesture scale onto a preview-resized box so the drawn size
 * (box × scale) stays continuous across the re-render. */
export function rebaseGestureScale(scale: number, prevSize: number, newSize: number): number {
  return newSize > 0 ? scale * (prevSize / newSize) : scale
}
