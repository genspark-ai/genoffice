/**
 * Konva's Transformer writes a node's matrix back as a turn and a scale, and a mirror has
 * two such readings: a left-to-right flip comes back as a half turn with a top-to-bottom
 * one. The model keeps its own flips, so the turn is read against them: with both signs
 * off, the model's flips a half turn on are the same matrix, whatever the drag was (a corner
 * taken through the frame included). Konva never hands back a negative scaleX.
 */
export function rotationUnderFlips(
  rotation: number,
  scaleX: number,
  scaleY: number,
  flipH: boolean,
  flipV: boolean,
): number {
  if (scaleX < 0 === flipH || scaleY < 0 === flipV) return rotation
  const deg = Math.round((rotation + 180) * 1e6) / 1e6
  return deg > 180 ? deg - 360 : deg
}
