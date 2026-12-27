export interface GrainPoint {
  x: number
  y: number
}

export interface PencilGrain {
  /** SVG path data, one short dash per speck; also what `new Path2D` takes */
  d: string
  /** the specks' stroke width */
  speck: number
}

/** graphite lets the paper through: the specks' opacity */
export const PENCIL_GRAIN_ALPHA = 0.75

/** past this a stroke is drawn as a plain line: points come from files too */
const MAX_SPECKS = 40_000

/** a seeded random source, so the grain is the same on every render */
function mulberry(seed: number): () => number {
  let a = seed >>> 0
  return () => {
    a = (a + 0x6d2b79f5) | 0
    let t = Math.imul(a ^ (a >>> 15), 1 | a)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

const cache = new WeakMap<readonly GrainPoint[], { width: number; grain: PencilGrain | null }>()

/**
 * A pencil stroke: specks of graphite scattered over a band of the pencil's
 * width, thinner towards its edges. The specks are laid pixel by pixel along the
 * path, so those already drawn stay put while a live stroke grows, and they do
 * not depend on where the stroke stands, so it keeps its grain when it is
 * re-anchored, saved or rasterized. `lift` thins the grain out towards the end.
 * Null when the stroke is too long to be drawn in specks.
 */
export function pencilGrain(
  points: readonly GrainPoint[],
  width: number,
  lift = false,
): PencilGrain | null {
  const known = lift ? undefined : cache.get(points)
  if (known && known.width === width) return known.grain
  const grain = scatter(points, width, lift)
  if (!lift) cache.set(points, { width, grain })
  return grain
}

function scatter(points: readonly GrainPoint[], width: number, lift: boolean): PencilGrain | null {
  let total = 0
  for (let i = 1; i < points.length; i++)
    total += Math.hypot(points[i]!.x - points[i - 1]!.x, points[i]!.y - points[i - 1]!.y)
  const speck = Math.min(0.8, Math.max(0.6, width * 0.13))
  /** tries per px of path; about four in five are kept */
  const tries = (0.6 * width) / (speck * speck)
  if (!((total + width) * tries < MAX_SPECKS)) return null

  const rand = mulberry(7)
  const out: string[] = []
  const reach = Math.max(0, width - speck) / 2
  const dash = (x: number, y: number) =>
    out.push(
      `M${x.toFixed(1)} ${y.toFixed(1)}l${(rand() * 1.5 * speck).toFixed(1)} ${((rand() - 0.5) * speck).toFixed(1)}`,
    )

  // the round start, all there is of a tap
  const first = points[0]
  if (!first) return { d: '', speck }
  for (let i = 0; i < width * tries * 0.7; i++) {
    const r = Math.sqrt(rand()) * reach
    const a = rand() * 2 * Math.PI
    dash(first.x + r * Math.cos(a), first.y + r * Math.sin(a))
  }

  let done = 0
  let next = 0.5
  for (let i = 1; i < points.length; i++) {
    const a = points[i - 1]!
    const b = points[i]!
    const len = Math.hypot(b.x - a.x, b.y - a.y)
    if (len === 0) continue
    const ux = (b.x - a.x) / len
    const uy = (b.y - a.y) / len
    for (; next <= done + len; next++) {
      const n = Math.floor(tries + rand())
      for (let k = 0; k < n; k++) {
        const across = rand() * 2 - 1
        const along = next - done + rand() - 0.5
        const keep = (1 - 0.6 * across * across) * (lift ? 1 - (0.85 * next) / total : 1)
        if (rand() > keep) continue
        dash(a.x + ux * along - uy * across * reach, a.y + uy * along + ux * across * reach)
      }
    }
    done += len
  }
  return { d: out.join(''), speck }
}
