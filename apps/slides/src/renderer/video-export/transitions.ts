/**
 * Canvas compositing of the page transitions: one frame of `kind` between the page left and
 * the page entered. The show, Presenter View, the editor preview and the exported video all
 * draw through here, so a transition looks the same in each. The rigid 3-D effects of
 * PowerPoint are quads under a camera (spatial-transitions.ts); the cloth, shard and paper
 * ones are meshes and pieces under the same camera (mesh-transitions.ts). Morph is not here:
 * it is a Konva tween of the elements.
 */
import type { TransitionKind, TransitionVariant } from '../../shared/ipc'
import { defaultTransitionVariant, transitionVariantsOf } from '../transition-options'
import { drawMesh, isMesh } from './mesh-transitions'
import { drawSpatial, isSpatial } from './spatial-transitions'
import type { PlayedTransition } from './timeline'

type Easing = (t: number) => number
type Img = CanvasImageSource
type Ctx = CanvasRenderingContext2D
type Drawn = Exclude<PlayedTransition, 'morph'>

/** cubic-bezier(x1, y1, x2, y2) as CSS defines it, solved for y at a given x. */
export function cubicBezier(x1: number, y1: number, x2: number, y2: number): Easing {
  const sample = (a: number, b: number, t: number) =>
    ((1 - 3 * b + 3 * a) * t + (3 * b - 6 * a)) * t * t + 3 * a * t
  return (x) => {
    if (x <= 0) return 0
    if (x >= 1) return 1
    let lo = 0
    let hi = 1
    let t = x
    for (let i = 0; i < 24; i++) {
      const cx = sample(x1, x2, t)
      if (Math.abs(cx - x) < 1e-5) break
      if (cx < x) lo = t
      else hi = t
      t = (lo + hi) / 2
    }
    return sample(y1, y2, t)
  }
}

const EASE = cubicBezier(0.25, 0.1, 0.25, 1)
const EASE_OUT = cubicBezier(0, 0, 0.58, 1)
const EASE_IN_OUT = cubicBezier(0.42, 0, 0.58, 1)
const LINEAR: Easing = (t) => t

const EASING: Partial<Record<Drawn, Easing>> = {
  fade: EASE,
  push: EASE_OUT,
  pan: cubicBezier(0.2, 0, 0.36, 1),
  wipe: EASE_OUT,
  split: EASE_OUT,
  shape: EASE_OUT,
  cover: EASE,
  pull: EASE,
  dissolve: (t) => Math.floor(t * 12) / 12,
  cut: LINEAR,
  flash: LINEAR,
  randomBars: LINEAR,
  checkerboard: LINEAR,
  blinds: LINEAR,
  clock: LINEAR,
}

/**
 * Dynamic Content: PowerPoint moves only the content of these and holds the background.
 * Drawn that way when the caller hands over the backgrounds apart (see drawTransition);
 * otherwise the whole page moves.
 */
export const WHOLE_PAGE: readonly TransitionKind[] = [
  'pan',
  'ferrisWheel',
  'conveyor',
  'rotate',
  'window',
  'orbit',
  'flyThrough',
]

const clamp = (v: number) => Math.min(1, Math.max(0, v))

/** Fixed pseudo-random numbers in 0..1, so every frame and every screen draws the same pattern. */
const NOISE: number[] = (() => {
  const out: number[] = []
  let seed = 0x9e3779b9
  for (let i = 0; i < 4096; i++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0
    out.push(seed / 0x100000000)
  }
  return out
})()
const noise = (i: number) => NOISE[i & 4095]!

const DISSOLVE_COLS = 32
const DISSOLVE_ROWS = 18

/** Fixed pseudo-random order in which dissolve blocks switch to the new page. */
const DISSOLVE_ORDER: number[] = (() => {
  const n = DISSOLVE_COLS * DISSOLVE_ROWS
  const order = Array.from({ length: n }, (_, i) => i)
  let seed = 0x9e3779b9
  for (let i = n - 1; i > 0; i--) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0
    const j = seed % (i + 1)
    ;[order[i], order[j]] = [order[j]!, order[i]!]
  }
  return order
})()

type Side = 'fromBottom' | 'fromLeft' | 'fromRight' | 'fromTop'
type Corner = 'fromTopRight' | 'fromBottomRight' | 'fromTopLeft' | 'fromBottomLeft'
type Rect = [x: number, y: number, w: number, h: number]

/** Unit vector pointing at where a page entering "from" a side or corner starts. */
const ORIGIN: Record<Side | Corner, [number, number]> = {
  fromBottom: [0, 1],
  fromTop: [0, -1],
  fromLeft: [-1, 0],
  fromRight: [1, 0],
  fromTopRight: [1, -1],
  fromBottomRight: [1, 1],
  fromTopLeft: [-1, -1],
  fromBottomLeft: [-1, 1],
}

/** Where a page entering from `side` is drawn at progress p (it rests at 0,0 when p is 1). */
export function entryOffset(
  side: Side | Corner,
  p: number,
  w: number,
  h: number,
): [number, number] {
  const q = 1 - p
  const [ox, oy] = ORIGIN[side]
  return [ox * q * w, oy * q * h]
}

/** The part of the new page shown at progress p by a wipe or a split. */
export function revealRects(variant: TransitionVariant, p: number, w: number, h: number): Rect[] {
  switch (variant) {
    case 'fromRight':
      return [[(1 - p) * w, 0, p * w, h]]
    case 'fromLeft':
      return [[0, 0, p * w, h]]
    case 'fromTop':
      return [[0, 0, w, p * h]]
    case 'fromBottom':
      return [[0, (1 - p) * h, w, p * h]]
    case 'horizontalOut':
      return [[0, (h / 2) * (1 - p), w, h * p]]
    case 'verticalOut':
      return [[(w / 2) * (1 - p), 0, w * p, h]]
    case 'horizontalIn':
      return [
        [0, 0, w, (h / 2) * p],
        [0, h - (h / 2) * p, w, (h / 2) * p],
      ]
    case 'verticalIn':
      return [
        [0, 0, (w / 2) * p, h],
        [w - (w / 2) * p, 0, (w / 2) * p, h],
      ]
    default:
      return [[0, 0, w, h]]
  }
}

/** The corner triangle (growing into the whole page) a diagonal wipe has shown at progress p. */
export function cornerReveal(corner: Corner, p: number, w: number, h: number): number[][] {
  const [ox, oy] = ORIGIN[corner]
  // the line x/w + y/h = 2p swept from the top-left corner, mirrored to the corner asked for
  const d = 2 * p
  const pts =
    d <= 1
      ? [
          [0, 0],
          [d, 0],
          [0, d],
        ]
      : [
          [0, 0],
          [1, 0],
          [1, d - 1],
          [d - 1, 1],
          [0, 1],
        ]
  return pts.map(([x, y]) => [(ox > 0 ? 1 - x! : x!) * w, (oy > 0 ? 1 - y! : y!) * h])
}

function poly(ctx: Ctx, pts: number[][]): void {
  pts.forEach(([x, y], i) => (i ? ctx.lineTo(x!, y!) : ctx.moveTo(x!, y!)))
  ctx.closePath()
}

function clipped(ctx: Ctx, img: Img, path: () => void, rule: CanvasFillRule = 'nonzero'): void {
  ctx.save()
  ctx.beginPath()
  path()
  ctx.clip(rule)
  ctx.drawImage(img, 0, 0)
  ctx.restore()
}

/** The page scaled about its centre, moved by (dx, dy), turned by `rot`, at `alpha`. */
function placed(
  ctx: Ctx,
  img: Img,
  w: number,
  h: number,
  o: { s?: number; sx?: number; sy?: number; dx?: number; dy?: number; rot?: number; a?: number },
): void {
  const a = clamp(o.a ?? 1)
  if (a <= 0) return
  ctx.save()
  ctx.globalAlpha = a
  ctx.translate(w / 2 + (o.dx ?? 0), h / 2 + (o.dy ?? 0))
  if (o.rot) ctx.rotate(o.rot)
  ctx.scale(o.sx ?? o.s ?? 1, o.sy ?? o.s ?? 1)
  ctx.drawImage(img, -w / 2, -h / 2)
  ctx.restore()
}

function black(ctx: Ctx, w: number, h: number, alpha = 1): void {
  if (alpha <= 0) return
  ctx.save()
  ctx.globalAlpha = clamp(alpha)
  ctx.fillStyle = '#000'
  ctx.fillRect(0, 0, w, h)
  ctx.restore()
}

/** A grid of tiles, each drawn by `each` with its own delayed progress q. */
function tiles(
  cols: number,
  rows: number,
  p: number,
  spread: number,
  delay: (cx: number, cy: number, i: number) => number,
  each: (x: number, y: number, tw: number, th: number, q: number, i: number) => void,
  w: number,
  h: number,
): void {
  const tw = w / cols
  const th = h / rows
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      const i = r * cols + c
      const q = clamp((p - delay((c + 0.5) / cols, (r + 0.5) / rows, i) * spread) / (1 - spread))
      each(c * tw, r * th, tw, th, q, i)
    }
  }
}

const isCorner = (v: TransitionVariant | null): v is Corner =>
  v === 'fromTopRight' || v === 'fromBottomRight' || v === 'fromTopLeft' || v === 'fromBottomLeft'

/**
 * Draw the frame at raw progress u (0..1, linear in time) of `kind` between `prev` and `next`,
 * both already the output size. `variant` is the choice the slide sets; one the kind does
 * not have, or none, plays the kind's first.
 */
export function drawTransition(
  ctx: Ctx,
  prev: Img,
  next: Img,
  kind: Drawn,
  u: number,
  w: number,
  h: number,
  variant: TransitionVariant | null = null,
  /**
   * The two pages' backgrounds on their own. With them, and for a Dynamic Content kind,
   * `prev` and `next` are the pages' content alone: the background stays put, fading from
   * one to the other, and only the content moves.
   */
  backdrop: { prev: Img; next: Img } | null = null,
): void {
  const v =
    variant && transitionVariantsOf(kind).includes(variant)
      ? variant
      : defaultTransitionVariant(kind)
  const held = backdrop != null && WHOLE_PAGE.includes(kind)
  if (held) {
    ctx.save()
    ctx.globalAlpha = 1
    ctx.drawImage(backdrop.prev, 0, 0)
    ctx.globalAlpha = (EASING[kind] ?? EASE_IN_OUT)(clamp(u))
    ctx.drawImage(backdrop.next, 0, 0)
    ctx.restore()
  }
  if (isSpatial(kind)) return drawSpatial(ctx, prev, next, kind, v, u, w, h, held)
  if (isMesh(kind)) return drawMesh(ctx, prev, next, kind, v, u, w, h)
  const p = (EASING[kind] ?? EASE_IN_OUT)(clamp(u))
  ctx.save()
  ctx.globalAlpha = 1
  switch (kind) {
    case 'fade':
      if (v === 'throughBlack') {
        ctx.drawImage(p < 0.5 ? prev : next, 0, 0)
        black(ctx, w, h, 1 - Math.abs(2 * p - 1))
      } else {
        ctx.drawImage(prev, 0, 0)
        ctx.globalAlpha = p
        ctx.drawImage(next, 0, 0)
      }
      break
    case 'cut':
      // through black the screen goes dark for the first half, then shows the next slide
      if (v === 'throughBlack' && p < 0.5) black(ctx, w, h, 1)
      else ctx.drawImage(next, 0, 0)
      break
    case 'flash': {
      ctx.drawImage(p < 0.3 ? prev : next, 0, 0)
      ctx.globalAlpha = p < 0.3 ? p / 0.3 : 1 - (p - 0.3) / 0.7
      ctx.fillStyle = '#fff'
      ctx.fillRect(0, 0, w, h)
      break
    }
    case 'push':
    case 'pan': {
      // the leaving page is pushed out by the entering one: it moves the same way, one page ahead
      const [x, y] = entryOffset(v as Side, p, w, h)
      const [ex, ey] = entryOffset(v as Side, 0, w, h)
      ctx.drawImage(prev, x - ex, y - ey)
      ctx.drawImage(next, x, y)
      break
    }
    case 'cover': {
      ctx.drawImage(prev, 0, 0)
      const [x, y] = entryOffset(v as Side | Corner, p, w, h)
      ctx.drawImage(next, x, y)
      break
    }
    case 'pull': {
      // the page left slides off the way the new one would have come in, uncovering it
      ctx.drawImage(next, 0, 0)
      const [x, y] = entryOffset(v as Side | Corner, 1 - p, w, h)
      ctx.drawImage(prev, -x, -y)
      break
    }
    case 'wipe':
    case 'split':
      ctx.drawImage(prev, 0, 0)
      clipped(ctx, next, () => {
        if (isCorner(v)) return poly(ctx, cornerReveal(v, p, w, h))
        for (const [x, y, rw, rh] of revealRects(v!, p, w, h)) {
          ctx.rect(x, y, Math.max(0, rw), Math.max(0, rh))
        }
      })
      break
    case 'reveal': {
      // the page left stays put and dims; the new one drifts in from the side as it appears
      const dir = v === 'smoothlyFromLeft' || v === 'throughBlackFromLeft' ? -1 : 1
      const through = v === 'throughBlackFromRight' || v === 'throughBlackFromLeft'
      const out = through ? clamp(p * 2) : 0
      const inn = through ? clamp(p * 2 - 1) : p
      ctx.drawImage(prev, 0, 0)
      black(ctx, w, h, out)
      placed(ctx, next, w, h, { dx: dir * (1 - inn) * w * 0.08, a: inn })
      break
    }
    case 'randomBars': {
      ctx.drawImage(prev, 0, 0)
      const across = v === 'horizontal'
      const n = 90
      const size = (across ? h : w) / n
      clipped(ctx, next, () => {
        for (let i = 0; i < n; i++) {
          if (noise(i * 7 + 3) > p) continue
          if (across) ctx.rect(0, i * size, w, size + 0.5)
          else ctx.rect(i * size, 0, size + 0.5, h)
        }
      })
      break
    }
    case 'shape': {
      ctx.drawImage(prev, 0, 0)
      const cx = w / 2
      const cy = h / 2
      if (v === 'in') {
        // the new page closes in from the edges: everything but a shrinking box
        clipped(
          ctx,
          next,
          () => {
            ctx.rect(0, 0, w, h)
            ctx.rect(cx * p, cy * p, w * (1 - p), h * (1 - p))
          },
          'evenodd',
        )
        break
      }
      clipped(ctx, next, () => {
        if (v === 'diamond') {
          poly(ctx, [
            [cx - w * p, cy],
            [cx, cy - h * p],
            [cx + w * p, cy],
            [cx, cy + h * p],
          ])
        } else if (v === 'plus') {
          ctx.rect(0, cy * (1 - p), w, h * p)
          ctx.rect(cx * (1 - p), 0, w * p, h)
        } else if (v === 'out') {
          ctx.rect(cx * (1 - p), cy * (1 - p), w * p, h * p)
        } else {
          // CSS circle(75%): the percentage is of sqrt(w² + h²) / sqrt(2)
          const r = p * 0.75 * (Math.hypot(w, h) / Math.SQRT2)
          ctx.arc(cx, cy, Math.max(0, r), 0, Math.PI * 2)
        }
      })
      break
    }
    case 'dissolve': {
      ctx.drawImage(prev, 0, 0)
      const shown = Math.round(p * DISSOLVE_ORDER.length)
      const bw = w / DISSOLVE_COLS
      const bh = h / DISSOLVE_ROWS
      clipped(ctx, next, () => {
        for (let i = 0; i < shown; i++) {
          const k = DISSOLVE_ORDER[i]!
          const col = k % DISSOLVE_COLS
          const row = Math.floor(k / DISSOLVE_COLS)
          // Overlap a hair so block seams do not show as hairlines
          ctx.rect(col * bw, row * bh, bw + 0.5, bh + 0.5)
        }
      })
      break
    }
    case 'checkerboard': {
      ctx.drawImage(prev, 0, 0)
      const down = v === 'fromTop'
      clipped(ctx, next, () => {
        tiles(
          8,
          6,
          p,
          0.5,
          (_cx, _cy, i) => ((i % 8) + Math.floor(i / 8)) % 2,
          (x, y, tw, th, q) => {
            if (q <= 0) return
            if (down) ctx.rect(x, y, tw + 0.5, th * q)
            else ctx.rect(x, y, tw * q, th + 0.5)
          },
          w,
          h,
        )
      })
      break
    }
    case 'blinds': {
      ctx.drawImage(prev, 0, 0)
      const n = 6
      clipped(ctx, next, () => {
        for (let i = 0; i < n; i++) {
          if (v === 'horizontal') ctx.rect(0, (i * h) / n, w, (h / n) * p)
          else ctx.rect((i * w) / n, 0, (w / n) * p, h)
        }
      })
      break
    }
    case 'comb': {
      const across = v !== 'vertical'
      const n = 10
      for (let i = 0; i < n; i++) {
        const dir = i % 2 ? 1 : -1
        ctx.save()
        ctx.beginPath()
        if (across) ctx.rect(0, (i * h) / n, w, h / n + 0.5)
        else ctx.rect((i * w) / n, 0, w / n + 0.5, h)
        ctx.clip()
        const shift = (across ? w : h) * dir
        const at = (q: number): [number, number] => (across ? [shift * q, 0] : [0, shift * q])
        ctx.drawImage(prev, ...at(-p))
        ctx.drawImage(next, ...at(1 - p))
        ctx.restore()
      }
      break
    }
    case 'clock': {
      ctx.drawImage(prev, 0, 0)
      const r = Math.hypot(w, h)
      const top = -Math.PI / 2
      clipped(ctx, next, () => {
        ctx.moveTo(w / 2, h / 2)
        if (v === 'wedge') ctx.arc(w / 2, h / 2, r, top - Math.PI * p, top + Math.PI * p)
        else if (v === 'counterclockwise') ctx.arc(w / 2, h / 2, r, top - 2 * Math.PI * p, top)
        else ctx.arc(w / 2, h / 2, r, top, top + 2 * Math.PI * p)
        ctx.closePath()
      })
      break
    }
  }
  ctx.restore()
}
