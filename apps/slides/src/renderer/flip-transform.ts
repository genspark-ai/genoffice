/**
 * Konva's Transformer writes a node's matrix back as a turn and a scale, and a mirror has
 * two such readings: a left-to-right flip comes back as a half turn with a top-to-bottom
 * one. The model keeps its own flips, so the turn and the flips are read together against
 * the model's current state: pick the equivalent (flipH, flipV, rotation) triple that
 * reproduces the matrix on screen with the fewest flip changes, then the smallest turn
 * change. A resize handle dragged through the opposite edge therefore commits the mirror
 * instead of snapping back to the pre-drag orientation on mouse release (genoffice#3557).
 */
export interface FlipDecision {
  flipH: boolean
  flipV: boolean
  rotationDeg: number
}

function signedDeg(deg: number): number {
  // Normalize in microdegrees to absorb Konva's floating-point noise while
  // retaining every 1/60000-degree step that a PPTX can encode.
  const turn = 360 * 1e6
  const n = ((Math.round(deg * 1e6) % turn) + turn) % turn
  return (n >= turn / 2 ? n - turn : n) / 1e6
}

function angleDistance(a: number, b: number): number {
  return Math.abs(signedDeg(a - b))
}

export function flipDecisionUnderResize(
  rotation: number,
  scaleX: number,
  scaleY: number,
  flipH: boolean,
  flipV: boolean,
  /** the model's rotation before the gesture, used to pick the closest equivalent reading */
  modelRotation = 0,
): FlipDecision {
  // Drawn linear matrix D = R(rotation) · S(scaleX, scaleY), up to positive sizes.
  // A negative X scale reverses the first axis by exactly half a turn.
  const turns = rotation + (scaleX < 0 ? 180 : 0)
  // D = R(turns) · S(|scaleX|, sign(scaleX)·scaleY), so this is the signed Y mirror
  const ySign = Math.sign(scaleX * scaleY) || 1
  // Two absolute flip states reproduce the same matrix D:
  //  A: (false, ySign < 0) with turn `turns`
  //  B: (true, !(ySign < 0)) with turn `turns + 180`
  const candidates: FlipDecision[] = [
    { flipH: false, flipV: ySign < 0, rotationDeg: signedDeg(turns) },
    { flipH: true, flipV: ySign >= 0, rotationDeg: signedDeg(turns + 180) },
  ]
  const score = (c: FlipDecision): number =>
    (c.flipH !== flipH ? 1 : 0) * 181 +
    (c.flipV !== flipV ? 1 : 0) * 181 +
    angleDistance(c.rotationDeg, modelRotation)
  const chosen = candidates.reduce((best, c) => (score(c) < score(best) ? c : best))
  return chosen
}

/** Rotation of the model that reproduces the drawn matrix alongside the chosen flips. */
export function rotationUnderFlips(
  rotation: number,
  scaleX: number,
  scaleY: number,
  flipH: boolean,
  flipV: boolean,
  modelRotation = 0,
): number {
  return flipDecisionUnderResize(rotation, scaleX, scaleY, flipH, flipV, modelRotation).rotationDeg
}
