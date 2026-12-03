/**
 * The transitions PowerPoint plays as a simulation: paper that curls and folds, cloth, shards
 * and flying pieces. A frame is the page cut into textured triangles, each moved in space,
 * seen through the camera of spatial-transitions.ts and painted far to near on the 2-D canvas.
 * Every number comes from the progress alone, so a frame is the same on every machine.
 * Drape, Shred, Prestige, Crush, Origami, Vortex and Fracture follow a movie PowerPoint for Mac
 * exported; the rest were not measured.
 */
import type { TransitionVariant } from '../../shared/ipc'
import { affineThrough } from './spatial-transitions'

type Img = CanvasImageSource
type Ctx = CanvasRenderingContext2D
type V3 = [number, number, number]

export const MESH_KINDS = [
  'pageCurl',
  'peelOff',
  'drape',
  'curtains',
  'wind',
  'prestige',
  'ripple',
  'vortex',
  'shred',
  'fracture',
  'crush',
  'origami',
  'airplane',
  'honeycomb',
  'glitter',
] as const
export type MeshKind = (typeof MESH_KINDS)[number]

export const isMesh = (kind: string): kind is MeshKind =>
  (MESH_KINDS as readonly string[]).includes(kind)

/** A point of the sheet: where it is on the page, where it is now (z toward the viewer), in pixels. */
export interface Vtx {
  sx: number
  sy: number
  x: number
  y: number
  z: number
  /** where it lies on the sheet folded flat so far, and under how many folds */
  fx: number
  fy: number
  layer: number
}

export interface Tri {
  a: Vtx
  b: Vtx
  c: Vtx
  alpha?: number
}

export interface Mesh {
  v: Vtx[]
  tris: Tri[]
}

/** Eye distance from the screen plane in slide heights, as the spatial transitions have it. */
const EYE = 1.5
const LIGHT: V3 = [-0.3, -0.45, 0.84]
const GROW = 0.7
const LAYER = 0.4

const clamp = (v: number) => Math.min(1, Math.max(0, v))
const smooth = (t: number) => t * t * (3 - 2 * t)
/** How far t is through the stretch from a to b. */
const span = (t: number, a: number, b: number) => clamp((t - a) / (b - a))
const steps = (from: number, to: number, n: number) =>
  Array.from({ length: n + 1 }, (_, i) => from + ((to - from) * i) / n)

/** A fixed number in 0..1 for (i, salt). */
export function rnd(i: number, salt = 0): number {
  let x = Math.imul(i + 1, 0x9e3779b1) ^ Math.imul(salt + 1, 0x85ebca6b)
  x = Math.imul(x ^ (x >>> 15), 0x2c1b3c6d)
  x = Math.imul(x ^ (x >>> 12), 0x297a2d39)
  return ((x ^ (x >>> 15)) >>> 0) / 0x100000000
}

const vtx = (x: number, y: number): Vtx => ({ sx: x, sy: y, x, y, z: 0, fx: x, fy: y, layer: 0 })

/** The sheet between the given columns and rows, two triangles a cell; `slash` picks the cells cut "/". */
export function grid(
  xs: number[],
  ys: number[],
  slash: (i: number, j: number) => boolean = () => false,
): Mesh {
  const v = ys.flatMap((y) => xs.map((x) => vtx(x, y)))
  const tris: Tri[] = []
  const n = xs.length
  for (let j = 0; j + 1 < ys.length; j++)
    for (let i = 0; i + 1 < n; i++) {
      const a = v[j * n + i]!
      const b = v[j * n + i + 1]!
      const c = v[(j + 1) * n + i]!
      const d = v[(j + 1) * n + i + 1]!
      if (slash(i, j)) tris.push({ a, b, c }, { a: b, b: d, c })
      else tris.push({ a, b, c: d }, { a, b: d, c })
    }
  return { v, tris }
}

/** The same sheet for the choice that runs the other way: left and right change places. */
function mirrored(m: Mesh, w: number, on: boolean): Mesh {
  if (on)
    for (const p of m.v) {
      p.sx = w - p.sx
      p.x = w - p.x
    }
  return m
}

/** v turned by `angle` about the unit axis k. */
function spin(v: V3, k: V3, angle: number): V3 {
  const c = Math.cos(angle)
  const s = Math.sin(angle)
  const along = (k[0] * v[0] + k[1] * v[1] + k[2] * v[2]) * (1 - c)
  return [
    v[0] * c + (k[1] * v[2] - k[2] * v[1]) * s + k[0] * along,
    v[1] * c + (k[2] * v[0] - k[0] * v[2]) * s + k[1] * along,
    v[2] * c + (k[0] * v[1] - k[1] * v[0]) * s + k[2] * along,
  ]
}

interface Look {
  /** What the back of the sheet shows; the page itself when left out */
  back?: Img
  /** The back shows its page as it lies on the far side: x counted from this width */
  mirror?: number
  /** Paper white over the back */
  wash?: number
  /** How strongly a face turned from the light darkens, and one turned to it brightens */
  light?: number
}

/** Paint the sheet as the eye sees it, far faces first. */
export function paintMesh(
  ctx: Ctx,
  img: Img,
  m: Mesh,
  w: number,
  h: number,
  look: Look = {},
): void {
  const eye = EYE * h
  const seen = (p: Vtx): [number, number] => {
    const k = eye / (eye - p.z)
    return [w / 2 + (p.x - w / 2) * k, h / 2 + (p.y - h / 2) * k]
  }
  const order = m.tris
    .map((t, i) => ({
      t,
      i,
      d: t.a.z + t.b.z + t.c.z + (t.a.layer + t.b.layer + t.c.layer) * LAYER,
    }))
    .sort((p, q) => p.d - q.d || p.i - q.i)
  // a triangle is a path filled with the page as a pattern: no clip to set up and tear down for each
  const face = ctx.createPattern(img, 'no-repeat')
  const rear = look.back ? ctx.createPattern(look.back, 'no-repeat') : face
  ctx.save()
  for (const { t } of order) {
    const alpha = clamp(t.alpha ?? 1)
    if (alpha <= 0 || Math.max(t.a.z, t.b.z, t.c.z) > eye * 0.9) continue
    const pa = seen(t.a)
    const pb = seen(t.b)
    const pc = seen(t.c)
    const turned = (pb[0] - pa[0]) * (pc[1] - pa[1]) - (pc[0] - pa[0]) * (pb[1] - pa[1])
    if (Math.abs(turned) < 0.25) continue
    const lie = (t.b.sx - t.a.sx) * (t.c.sy - t.a.sy) - (t.c.sx - t.a.sx) * (t.b.sy - t.a.sy)
    const front = turned * lie > 0
    const far = !front && look.mirror != null ? look.mirror : null
    const sx = (p: Vtx) => (far == null ? p.sx : far - p.sx)
    const map = affineThrough(
      [
        [sx(t.a), t.a.sy],
        [sx(t.b), t.b.sy],
        [sx(t.c), t.c.sy],
      ],
      [pa, pb, pc],
    )
    const fill = front ? face : rear
    if (!map || !fill) continue
    ctx.beginPath()
    // each edge pushed out a little, or the joints between neighbours show as lines
    const pts = [pa, pb, pc]
    const wind = turned > 0 ? 1 : -1
    pts.forEach((p, i) => {
      const before = pts[(i + 2) % 3]!
      const after = pts[(i + 1) % 3]!
      const l1 = Math.hypot(p[0] - before[0], p[1] - before[1]) || 1
      const l2 = Math.hypot(after[0] - p[0], after[1] - p[1]) || 1
      const n1x = (wind * (p[1] - before[1])) / l1
      const n1y = (-wind * (p[0] - before[0])) / l1
      const n2x = (wind * (after[1] - p[1])) / l2
      const n2y = (-wind * (after[0] - p[0])) / l2
      // the corner where the two pushed edges meet, held back where they meet far out
      const k = GROW / Math.max(0.25, 1 + n1x * n2x + n1y * n2y)
      const px = p[0] + (n1x + n2x) * k
      const py = p[1] + (n1y + n2y) * k
      if (i) ctx.lineTo(px, py)
      else ctx.moveTo(px, py)
    })
    ctx.closePath()
    ctx.save()
    ctx.transform(...map)
    ctx.globalAlpha = alpha
    ctx.fillStyle = fill
    ctx.fill()
    ctx.restore()
    if (!front && look.wash) {
      ctx.globalAlpha = alpha * look.wash
      ctx.fillStyle = '#fff'
      ctx.fill()
    }
    const tone = look.light ? (facing(t) - 1) * look.light : 0
    if (Math.abs(tone) > 0.01) {
      ctx.globalAlpha = alpha * (tone < 0 ? Math.min(0.8, -tone) : Math.min(0.4, tone))
      ctx.fillStyle = tone < 0 ? '#000' : '#fff'
      ctx.fill()
    }
  }
  ctx.restore()
}

/** How much light a face takes: 1 lying flat on the screen, less turned away, more turned to the lamp. */
function facing(t: Tri): number {
  const ux = t.b.x - t.a.x
  const uy = t.b.y - t.a.y
  const uz = t.b.z - t.a.z
  const vx = t.c.x - t.a.x
  const vy = t.c.y - t.a.y
  const vz = t.c.z - t.a.z
  let nx = uy * vz - uz * vy
  let ny = uz * vx - ux * vz
  let nz = ux * vy - uy * vx
  const len = Math.hypot(nx, ny, nz)
  if (len < 1e-9) return 1
  if (nz < 0) {
    nx = -nx
    ny = -ny
    nz = -nz
  }
  return (nx * LIGHT[0] + ny * LIGHT[1] + nz * LIGHT[2]) / len / LIGHT[2]
}

function clipped(ctx: Ctx, img: Img, pts: number[][]): void {
  ctx.save()
  ctx.beginPath()
  pts.forEach(([x, y], i) => (i ? ctx.lineTo(x!, y!) : ctx.moveTo(x!, y!)))
  ctx.closePath()
  ctx.clip()
  ctx.drawImage(img, 0, 0)
  ctx.restore()
}

/**
 * The part of the page between x0 and x1 cut into `n` bands that run along the line at
 * `alpha` from upright: a roll about that line bends the sheet only from band to band.
 */
export function bands(x0: number, x1: number, h: number, alpha: number, n: number): Mesh {
  const nx = Math.cos(alpha)
  const ny = Math.sin(alpha)
  const corners = [
    [x0, 0],
    [x1, 0],
    [x1, h],
    [x0, h],
  ]
  const across = corners.map(([x, y]) => x! * nx + y! * ny)
  const from = Math.min(...across)
  const to = Math.max(...across)
  const m: Mesh = { v: [], tris: [] }
  for (let i = 0; i < n; i++) {
    const lo = from + ((to - from) * i) / n
    const hi = from + ((to - from) * (i + 1)) / n
    // the page rectangle cut down to what lies between the two lines
    let shape = corners
    for (const [limit, sign] of [
      [lo, 1],
      [hi, -1],
    ] as const) {
      const side = (p: number[]) => sign * (p[0]! * nx + p[1]! * ny - limit)
      const kept: number[][] = []
      shape.forEach((p, k) => {
        const q = shape[(k + 1) % shape.length]!
        const dp = side(p)
        const dq = side(q)
        if (dp >= 0) kept.push(p)
        if (dp >= 0 !== dq >= 0) {
          const f = dp / (dp - dq)
          kept.push([p[0]! + (q[0]! - p[0]!) * f, p[1]! + (q[1]! - p[1]!) * f])
        }
      })
      shape = kept
    }
    const pts = shape.map(([x, y]) => vtx(x!, y!))
    m.v.push(...pts)
    for (let k = 1; k + 1 < pts.length; k++) m.tris.push({ a: pts[0]!, b: pts[k]!, c: pts[k + 1]! })
  }
  return m
}

/**
 * Roll the sheet over a cylinder of radius r lying along the line at `alpha` from upright,
 * `c` along its normal: what is past the line wraps over it and lies back on the other side.
 * Only the lifted faces are kept.
 */
export function curl(m: Mesh, c: number, alpha: number, r: number): Mesh {
  const nx = Math.cos(alpha)
  const ny = Math.sin(alpha)
  const lifted = new Set<Vtx>()
  for (const p of m.v) {
    const d = p.x * nx + p.y * ny - c
    if (d <= 0) continue
    lifted.add(p)
    const around = d / r
    const move = around < Math.PI ? r * Math.sin(around) - d : Math.PI * r - 2 * d
    p.x += nx * move
    p.y += ny * move
    p.z = around < Math.PI ? r * (1 - Math.cos(around)) : 2 * r
  }
  m.tris = m.tris.filter((t) => lifted.has(t.a) || lifted.has(t.b) || lifted.has(t.c))
  return m
}

function turnPage(
  ctx: Ctx,
  prev: Img,
  next: Img,
  kind: 'pageCurl' | 'peelOff',
  v: TransitionVariant | null,
  u: number,
  w: number,
  h: number,
): void {
  const flip = v === 'right' || v === 'doubleRight' || v === 'singleRight'
  const mx = (x: number) => (flip ? w - x : x)
  const q = smooth(u)
  const double = kind === 'pageCurl' && (v === 'doubleLeft' || v === 'doubleRight')
  const peel = kind === 'peelOff'
  const alpha = double ? 0 : peel ? 0.6 : 0.3 * (1 - q)
  // the last of a book page lies down flat; a loose page keeps its roll until it is gone
  const r = double ? h * 0.16 * Math.min(1, 3 * (1 - q)) + 0.5 : h * (peel ? 0.2 : 0.11)
  const nx = Math.cos(alpha)
  const ny = Math.sin(alpha)
  const from = w * nx + h * ny
  const c = double ? w - (w / 2) * q : from + (-r - 2 - from) * q
  ctx.drawImage(next, 0, 0)
  const shade = ctx.createLinearGradient(
    mx(c * nx),
    c * ny,
    mx((c + 2.5 * r) * nx),
    (c + 2.5 * r) * ny,
  )
  // the shadow under the lifted part goes as the last of the page does
  shade.addColorStop(0, `rgba(0,0,0,${0.35 * Math.min(1, 4 * (1 - q))})`)
  shade.addColorStop(1, 'rgba(0,0,0,0)')
  ctx.fillStyle = shade
  ctx.fillRect(0, 0, w, h)
  if (double) {
    clipped(ctx, prev, [
      [mx(0), 0],
      [mx(c + GROW), 0],
      [mx(c + GROW), h],
      [mx(0), h],
    ])
    const page = mirrored(curl(bands(w / 2, w, h, 0, 28), c, 0, r), w, flip)
    paintMesh(ctx, prev, page, w, h, { back: next, mirror: w, light: 0.9 })
    return
  }
  // the part still lying flat: everything short of the line
  const far = 3 * (w + h)
  const edge = c + GROW
  clipped(ctx, prev, [
    [mx(edge * nx - ny * far), edge * ny + nx * far],
    [mx(edge * nx + ny * far), edge * ny - nx * far],
    [mx(edge * nx + ny * far - nx * far), edge * ny - nx * far - ny * far],
    [mx(edge * nx - ny * far - nx * far), edge * ny + nx * far - ny * far],
  ])
  const page = mirrored(curl(bands(0, w, h, alpha, 56), c, alpha, r), w, flip)
  paintMesh(ctx, prev, page, w, h, { light: 0.9 })
}

/** A cloth taken by the middle of its top edge and whisked off upward, the corners trailing. */
function whisk(ctx: Ctx, prev: Img, next: Img, u: number, w: number, h: number): void {
  ctx.drawImage(next, 0, 0)
  const m = grid(steps(0, w, 24), steps(0, h, 16))
  // the cloth lies still while the hand takes hold
  const stir = smooth(span(u, 0.4, 0.6))
  const t = span(u, 0.52, 0.95)
  const far = Math.hypot(w / 2, h)
  for (const p of m.v) {
    const dx = p.x - w / 2
    const d = Math.hypot(dx, p.y) / far
    const g = clamp(t * 1.9 - d * 0.9)
    const rise = g * g * 2.6 * h
    const wave = Math.sin(d * 9 - u * 16) * (1 - d * 0.5)
    p.x -= dx * 0.45 * smooth(Math.min(1, g * 1.6))
    p.y -= rise + stir * 0.03 * h * Math.exp(-d * 3)
    p.z = stir * h * (0.05 * Math.exp(-d * 2.5) + 0.02 * wave) + 0.1 * h * Math.min(1, g * 2)
  }
  paintMesh(ctx, prev, m, w, h, { light: 0.8 })
}

/** The page entered let fall from the top edge as a hanging cloth: it swings past the page and settles. */
function drape(
  ctx: Ctx,
  prev: Img,
  next: Img,
  u: number,
  w: number,
  h: number,
  flip: boolean,
): void {
  ctx.drawImage(prev, 0, 0)
  const t = span(u, 0.3, 1)
  if (t <= 0) return
  const rows = 24
  const m = grid(steps(0, w, 12), steps(0, h, rows))
  // angle from hanging straight down, toward the viewer: the hem follows the top late
  const swing = (at: number) => {
    const s = clamp(at)
    return 2.5 * Math.cos(1.7 * Math.PI * s) * Math.exp(-3.6 * s) * (1 - s * s)
  }
  let y = 0
  let z = 0
  const cell = h / rows
  for (let j = 0; j <= rows; j++) {
    const along = j / rows
    if (j) {
      const a = swing(t - 0.1 * (along - 0.5 / rows))
      y += cell * Math.cos(a)
      z += cell * Math.sin(a)
    }
    const sway = 0.09 * w * along * Math.sin(2 * Math.PI * t) * Math.exp(-3 * t) * (1 - t)
    for (let i = 0; i <= 12; i++) {
      const p = m.v[j * 13 + i]!
      p.x += sway
      p.y = y
      p.z = z + 0.012 * h * along * Math.sin((i / 12) * 5 * Math.PI) * Math.abs(swing(t))
    }
  }
  paintMesh(ctx, next, mirrored(m, w, flip), w, h, { light: 0.45 })
}

function wind(
  ctx: Ctx,
  prev: Img,
  next: Img,
  u: number,
  w: number,
  h: number,
  flip: boolean,
): void {
  ctx.drawImage(next, 0, 0)
  const m = grid(steps(0, w, 32), steps(0, h, 10))
  const amp = 0.09 * h * smooth(span(u, 0, 0.3))
  const lead = w + span(u, 0.1, 1) ** 2 * 1.7 * w
  const squash = 1 - 0.3 * smooth(span(u, 0, 0.5))
  for (const p of m.v) {
    const behind = w - p.x
    const phase = (behind / (0.38 * w)) * 2 * Math.PI + u * 14
    // the edge the wind takes first flutters least: the rest of the sheet whips behind it
    const loose = 0.25 + (0.75 * behind) / w
    p.x = lead - behind * squash
    p.y += amp * 0.3 * loose * Math.sin(phase * 0.7 + (p.y / h) * 3)
    p.z = amp * loose * Math.sin(phase)
  }
  paintMesh(ctx, prev, mirrored(m, w, flip), w, h, { light: 1.2 })
}

function curtains(ctx: Ctx, prev: Img, next: Img, u: number, w: number, h: number): void {
  const q = smooth(u)
  ctx.drawImage(next, 0, 0)
  for (const right of [false, true]) {
    const m = grid(steps(0, w / 2, 27), steps(0, h, 6))
    for (const p of m.v) {
      // drawn by the rail at the top: the hem follows late
      const g = clamp(q * 1.2 - (0.2 * p.y) / h)
      const folds = Math.sin((p.x / (w / 2)) * 9 * Math.PI)
      p.z = 0.03 * h * folds * Math.min(1, 3 * g)
      p.x = p.x * (1 - g) - g * 0.03 * w
    }
    paintMesh(ctx, prev, mirrored(m, w, right), w, h, { light: 1.2 })
  }
}

let scratch: { canvas: HTMLCanvasElement | OffscreenCanvas; ctx: Ctx } | null = null

/** A second canvas of the frame's size to mix two pages on; null where there is none to be had. */
function scratchFor(ctx: Ctx, w: number, h: number): Ctx | null {
  if (!scratch) {
    const doc = (ctx.canvas as HTMLCanvasElement | undefined)?.ownerDocument
    const canvas = doc
      ? doc.createElement('canvas')
      : typeof OffscreenCanvas !== 'undefined'
        ? new OffscreenCanvas(w, h)
        : null
    const made = canvas?.getContext('2d') as Ctx | null | undefined
    if (!canvas || !made) return null
    scratch = { canvas, ctx: made }
  }
  if (scratch.canvas.width !== w || scratch.canvas.height !== h) {
    scratch.canvas.width = w
    scratch.canvas.height = h
  }
  return scratch.ctx
}

function ripple(
  ctx: Ctx,
  prev: Img,
  next: Img,
  v: TransitionVariant | null,
  u: number,
  w: number,
  h: number,
): void {
  const name = v ?? 'center'
  const ox = name === 'center' ? 0 : name.endsWith('Left') ? -1 : 1
  const oy = name === 'center' ? 0 : name.startsWith('fromTop') ? -1 : 1
  const cx = (w / 2) * (1 + ox)
  const cy = (h / 2) * (1 + oy)
  const reach = Math.hypot(Math.max(cx, w - cx), Math.max(cy, h - cy))
  const front = u * 1.2 * reach
  const band = 0.22 * reach
  const amp = 0.018 * reach * Math.sin(Math.PI * u)
  const xs = steps(0, w, 40)
  const ys = steps(0, h, 24)
  const waves = (): Mesh => {
    const m = grid(xs, ys)
    for (const p of m.v) {
      if (p.x <= 0 || p.y <= 0 || p.x >= w || p.y >= h) continue
      const d = Math.hypot(p.x - cx, p.y - cy)
      if (d < 1) continue
      const e = (d - front) / band
      const wave = amp * Math.sin(((d - front) / (0.2 * reach)) * 2 * Math.PI) * Math.exp(-e * e)
      p.x += ((p.x - cx) / d) * wave
      p.y += ((p.y - cy) / d) * wave
      p.z = wave * 1.5
    }
    return m
  }
  const mix = scratchFor(ctx, w, h)
  if (mix) {
    // the page entered inside the wave, the page left outside it, one soft edge between
    const inside = mix.createRadialGradient(cx, cy, Math.max(0, front - band), cx, cy, front)
    inside.addColorStop(0, 'rgba(0,0,0,1)')
    inside.addColorStop(1, 'rgba(0,0,0,0)')
    mix.globalCompositeOperation = 'source-over'
    mix.clearRect(0, 0, w, h)
    mix.drawImage(next, 0, 0)
    mix.globalCompositeOperation = 'destination-in'
    mix.fillStyle = inside
    mix.fillRect(0, 0, w, h)
    mix.globalCompositeOperation = 'destination-over'
    mix.drawImage(prev, 0, 0)
    paintMesh(ctx, mix.canvas, waves(), w, h, { light: 0.7 })
    return
  }
  paintMesh(ctx, prev, waves(), w, h, { light: 0.7 })
  ctx.save()
  ctx.beginPath()
  ctx.arc(cx, cy, front, 0, Math.PI * 2)
  ctx.clip()
  paintMesh(ctx, next, waves(), w, h, { light: 0.7 })
  ctx.restore()
}

const SIDE: Partial<Record<TransitionVariant, [number, number]>> = {
  fromLeft: [-1, 0],
  fromRight: [1, 0],
  fromTop: [0, -1],
  fromBottom: [0, 1],
}

function vortex(
  ctx: Ctx,
  prev: Img,
  next: Img,
  v: TransitionVariant | null,
  u: number,
  w: number,
  h: number,
): void {
  const [ox, oy] = SIDE[v ?? 'fromLeft'] ?? [-1, 0]
  const tx = -ox
  const ty = -oy
  const cols = 32
  const rows = 18
  const tw = w / cols
  const th = h / rows
  const eye = EYE * h
  ctx.fillStyle = '#000'
  ctx.fillRect(0, 0, w, h)
  const flying: Array<{
    img: Img
    c: number
    r: number
    x: number
    y: number
    z: number
    s: number
    flip: number
    a: number
  }> = []
  for (const leaving of [true, false]) {
    const img = leaving ? prev : next
    ctx.save()
    ctx.beginPath()
    for (let r = 0; r < rows; r++)
      for (let c = 0; c < cols; c++) {
        const i = r * cols + c
        const hx = (c + 0.5) * tw
        const hy = (r + 0.5) * th
        // 0 on the side named: the old page breaks up from there, and the new one settles there last
        const along = tx ? (tx > 0 ? hx / w : 1 - hx / w) : ty > 0 ? hy / h : 1 - hy / h
        const wait = along * 0.3 + rnd(i, 3) * 0.1
        const q = clamp(((leaving ? u : 1 - u) - wait) / 0.55)
        if (q >= 1) continue
        if (q <= 0) {
          ctx.rect(c * tw, r * th, tw + 0.5, th + 0.5)
          continue
        }
        const go = (leaving ? 1 : -1) * q * q * 0.8 * (tx ? w : h)
        const angle = rnd(i, 5) * 2 * Math.PI + q * 7
        const radius = h * 0.4 * q * (0.3 + 0.7 * rnd(i, 6))
        const off = radius * Math.cos(angle)
        const z = radius * Math.sin(angle)
        const k = eye / (eye - z)
        flying.push({
          img,
          c,
          r,
          x: w / 2 + (hx + tx * go - ty * off - w / 2) * k,
          y: h / 2 + (hy + ty * go + tx * off - h / 2) * k,
          z,
          s: k * (1 - 0.6 * Math.min(1, q * 5)),
          flip: Math.cos(q * Math.PI * (1 + 3 * rnd(i, 7))),
          a: 1 - q * q * q,
        })
      }
    ctx.clip()
    ctx.drawImage(img, 0, 0)
    ctx.restore()
  }
  flying.sort((p, q) => p.z - q.z)
  for (const f of flying) {
    if (Math.abs(f.flip) < 0.02) continue
    ctx.save()
    ctx.globalAlpha = clamp(f.a)
    ctx.translate(f.x, f.y)
    ctx.scale(f.s * f.flip, f.s)
    ctx.drawImage(f.img, f.c * tw, f.r * th, tw, th, -tw / 2, -th / 2, tw, th)
    ctx.restore()
  }
}

/** A rigid piece of the page (triangles as x, y runs) turned about its middle and moved. */
function piece(m: Mesh, pts: number[], axis: V3, angle: number, move: V3, alpha: number): void {
  const n = pts.length / 2
  let gx = 0
  let gy = 0
  for (let i = 0; i < n; i++) {
    gx += pts[2 * i]! / n
    gy += pts[2 * i + 1]! / n
  }
  const at = (i: number): Vtx => {
    const p = vtx(pts[2 * i]!, pts[2 * i + 1]!)
    const [x, y, z] = spin([p.x - gx, p.y - gy, 0], axis, angle)
    p.x = gx + x + move[0]
    p.y = gy + y + move[1]
    p.z = z + move[2]
    m.v.push(p)
    return p
  }
  for (let i = 0; i + 2 < n; i += 3) m.tris.push({ a: at(i), b: at(i + 1), c: at(i + 2), alpha })
}

const tumble = (i: number): V3 => {
  const a = rnd(i, 11) * 2 * Math.PI
  return [Math.cos(a) * 0.96, Math.sin(a) * 0.96, 0.28]
}

/**
 * Where the cut page stands on the dark stage, `away` from its place: 0 in it, 1 lost in the
 * distance, or past the viewer when it leaves by the `near` way.
 */
function recede(m: Mesh, away: number, w: number, h: number, near: boolean): void {
  const back = smooth(span(away, 0.05, 0.5)) * (1 + 0.25 * span(away, 0.5, 0.87))
  const gone = span(away, 0.87, 1) ** 2
  carry(
    m,
    [w / 2, h / 2, 0],
    [
      [[1, 0, 0], 0.22 * back],
      [[0, 1, 0], 0.12 * back],
    ],
    near
      ? [-0.03 * back * w, -0.04 * back * h, EYE * h * (1.2 * gone - 0.25 * back)]
      : [
          -(0.03 * back + 3 * gone) * w,
          -(0.04 * back + 3 * gone) * h,
          -EYE * h * (0.25 * back + 9 * gone),
        ],
  )
}

function shred(
  ctx: Ctx,
  prev: Img,
  next: Img,
  v: TransitionVariant | null,
  u: number,
  w: number,
  h: number,
): void {
  const particles = v === 'particlesIn' || v === 'particlesOut'
  ctx.fillStyle = '#000'
  ctx.fillRect(0, 0, w, h)
  // the page left is cut up and falls back into the dark; the page entered comes forward and closes up
  for (const leaving of [true, false]) {
    const away = leaving ? u / 0.62 : (0.96 - u) / 0.34
    if (away >= 1) continue
    const apart = smooth(span(away, 0.03, 0.45))
    const m: Mesh = { v: [], tris: [] }
    if (particles) {
      const cols = 24
      const rows = 14
      const shrink = 1 - 0.55 * apart
      for (let r = 0; r < rows; r++)
        for (let c = 0; c < cols; c++) {
          const i = r * cols + c
          const cx = ((c + 0.5) * w) / cols
          const cy = ((r + 0.5) * h) / rows
          const rx = (shrink * w) / cols / 2
          const ry = (shrink * h) / rows / 2
          piece(
            m,
            [-1, -1, 1, -1, 1, 1, -1, -1, 1, 1, -1, 1].map((k, n) =>
              n % 2 ? cy + k * ry : cx + k * rx,
            ),
            tumble(i),
            apart * (rnd(i, 2) - 0.5) * 1.6,
            [0, apart * (rnd(i, 3) - 0.5) * 0.05 * h, apart * (rnd(i, 4) - 0.5) * 0.3 * h],
            1,
          )
        }
    } else {
      const n = 30
      const cut = 3
      let x0 = 0
      for (let i = 0; i < n; i++) {
        const x1 = i + 1 === n ? w : ((i + 1 + (rnd(i, 1) - 0.5) * 0.7) * w) / n
        const pts: number[] = []
        for (let j = 0; j < cut; j++) {
          const y0 = (j * h) / cut
          const y1 = ((j + 1) * h) / cut
          pts.push(x0, y0, x1, y0, x1, y1, x0, y0, x1, y1, x0, y1)
        }
        piece(
          m,
          pts,
          [0, 1, 0],
          apart * (rnd(i, 2) - 0.5) * 0.5,
          [0, apart * (rnd(i, 3) - 0.5) * 0.16 * h, apart * (rnd(i, 4) - 0.5) * 0.25 * h],
          1,
        )
        x0 = x1
      }
    }
    recede(m, away, w, h, v === 'stripsOut' || v === 'particlesOut')
    paintMesh(ctx, leaving ? prev : next, m, w, h, { light: 0.5 })
  }
}

/** Where the ray from (ox, oy) at `angle` leaves the page. */
function toEdge(ox: number, oy: number, angle: number, w: number, h: number): [number, number] {
  const dx = Math.cos(angle)
  const dy = Math.sin(angle)
  const tx = dx > 0 ? (w - ox) / dx : dx < 0 ? -ox / dx : Infinity
  const ty = dy > 0 ? (h - oy) / dy : dy < 0 ? -oy / dy : Infinity
  const t = Math.min(tx, ty)
  return [ox + dx * t, oy + dy * t]
}

function fracture(ctx: Ctx, prev: Img, next: Img, u: number, w: number, h: number): void {
  ctx.drawImage(next, 0, 0)
  const ox = 0.52 * w
  const oy = 0.47 * h
  // cracks run from the point struck to the edges; a ray to each corner keeps every shard's rim on one edge
  const rays = [
    ...[0, w].flatMap((x) => [0, h].map((y) => Math.atan2(y - oy, x - ox))),
    ...Array.from(
      { length: 14 },
      (_, i) => ((i + 0.2 + 0.6 * rnd(i, 1)) / 14) * 2 * Math.PI - Math.PI,
    ),
  ].sort((a, b) => a - b)
  const eye = EYE * h
  const crack = smooth(span(u, 0.1, 0.22))
  const m: Mesh = { v: [], tris: [] }
  rays.forEach((a0, i) => {
    const a1 = rays[i + 1] ?? rays[0]! + 2 * Math.PI
    const e0 = toEdge(ox, oy, a0, w, h)
    const e1 = toEdge(ox, oy, a1, w, h)
    const on = (e: [number, number], f: number) => [ox + (e[0] - ox) * f, oy + (e[1] - oy) * f]
    let inner = 0
    for (let ring = 0; ring < 3; ring++) {
      const n = i * 3 + ring
      const outer = ring === 2 ? 1 : (ring ? 0.5 : 0.2) + 0.2 * rnd(n, 2)
      const [p0, p1, q0, q1] = [on(e0, inner), on(e1, inner), on(e0, outer), on(e1, outer)]
      const pts = ring ? [...p0, ...q0, ...q1, ...p0, ...q1, ...p1] : [...p0, ...q0, ...q1]
      inner = outer
      const mid = (a0 + a1) / 2
      const wait = 0.3 + 0.17 * rnd(n, 3)
      const fall = span(u, wait, wait + 0.5) ** 2
      const turn = (rnd(n, 5) < 0.5 ? -1 : 1) * (0.12 * crack + fall * (0.5 + 1.5 * rnd(n, 6)))
      piece(
        m,
        pts,
        tumble(n),
        turn,
        [
          Math.cos(mid) * (0.02 * crack + 0.12 * fall) * w,
          Math.sin(mid) * 0.02 * crack * w + fall * 1.5 * h,
          fall * eye * 0.25 * rnd(n, 8),
        ],
        1,
      )
    }
  })
  paintMesh(ctx, prev, m, w, h, { light: 0.7 })
}

function crush(ctx: Ctx, prev: Img, next: Img, u: number, w: number, h: number): void {
  ctx.drawImage(next, 0, 0)
  const m = grid(steps(0, w, 20), steps(0, h, 12))
  const k = smooth(span(u, 0.04, 0.55))
  const fall = span(u, 0.66, 1) ** 2
  m.v.forEach((p, i) => {
    const out = 1 + (rnd(i, 1) - 0.5) * 0.3 * k
    p.x = w / 2 + (p.x - w / 2) * (1 - 0.66 * k) * out + (rnd(i, 2) - 0.5) * 0.1 * h * k
    p.y =
      h / 2 +
      (p.y - h / 2) * (1 - 0.45 * k) * out +
      (rnd(i, 3) - 0.5) * 0.1 * h * k +
      fall * 1.05 * h
    p.z = (rnd(i, 4) - 0.5) * 0.14 * h * k
  })
  paintMesh(ctx, prev, m, w, h, { light: 0.25 })
}

/**
 * Fold the sheet along the line from a to b of the sheet as it lies folded so far: what is to the
 * left of the line turns by `angle` (toward the viewer when positive) about the crease.
 * A fold laid `flat` counts for the folds after it.
 */
export function fold(
  m: Mesh,
  ax: number,
  ay: number,
  bx: number,
  by: number,
  angle: number,
  flat = false,
): void {
  const len = Math.hypot(bx - ax, by - ay)
  const ux = (bx - ax) / len
  const uy = (by - ay) / len
  const off = (p: Vtx) => ux * (p.fy - ay) - uy * (p.fx - ax)
  const along = (p: Vtx) => ux * (p.fx - ax) + uy * (p.fy - ay)
  const eps = len * 1e-6
  const crease = m.v.filter((p) => Math.abs(off(p)) <= eps)
  const top = Math.min(...crease.map((p) => p.layer))
  const still = crease.filter((p) => p.layer === top)
  if (still.length < 2) return
  const from = still.reduce((p, q) => (along(q) < along(p) ? q : p))
  const to = still.reduce((p, q) => (along(q) > along(p) ? q : p))
  const span3 = Math.hypot(to.x - from.x, to.y - from.y, to.z - from.z)
  if (span3 < 1e-9) return
  const k: V3 = [(to.x - from.x) / span3, (to.y - from.y) / span3, (to.z - from.z) / span3]
  const [ox, oy, oz] = [from.x, from.y, from.z]
  for (const p of m.v) {
    const d = off(p)
    if (d <= eps) continue
    const [x, y, z] = spin([p.x - ox, p.y - oy, p.z - oz], k, angle)
    p.x = ox + x
    p.y = oy + y
    p.z = oz + z
    if (!flat) continue
    p.fx += 2 * d * uy
    p.fy -= 2 * d * ux
    p.layer++
  }
}

/** The whole sheet turned about a point, turn after turn, then moved. */
function carry(m: Mesh, g: V3, turns: Array<[V3, number]>, move: V3): void {
  for (const p of m.v) {
    let rel: V3 = [p.x - g[0], p.y - g[1], p.z - g[2]]
    for (const [axis, angle] of turns) rel = spin(rel, axis, angle)
    p.x = g[0] + rel[0] + move[0]
    p.y = g[1] + rel[1] + move[1]
    p.z = g[2] + rel[2] + move[2]
  }
}

// a fold laid flat stops a hair short of it, so the two leaves never share a plane
const LAID = Math.PI * 0.985

/**
 * The paper crane, in slide heights about its middle: where the page's middle, the middles of
 * its edges (top, right, bottom, left) and its corners (clockwise from top left) end up.
 */
const CRANE: V3[] = [
  [0, 0, 0.15],
  [-0.1, -0.62, -0.05],
  [0.6, -0.32, 0],
  [0.12, 0.52, 0.05],
  [-0.62, 0.28, 0.25],
  [-0.3, -0.12, -0.05],
  [0.18, -0.2, -0.05],
  [0.24, 0.08, -0.05],
  [-0.1, 0.26, -0.05],
]

function origami(
  ctx: Ctx,
  prev: Img,
  next: Img,
  u: number,
  w: number,
  h: number,
  flip: boolean,
): void {
  ctx.drawImage(next, 0, 0)
  const flat = [
    [w / 2, h / 2],
    [w / 2, 0],
    [w, h / 2],
    [w / 2, h],
    [0, h / 2],
    [0, 0],
    [w, 0],
    [w, h],
    [0, h],
  ]
  const folded = smooth(span(u, 0, 0.12))
  const fly = span(u, 0.62, 0.97) ** 2
  const beat = 0.18 * Math.sin(u * 22)
  const size = 0.85 * h
  const v = flat.map(([x, y], i) => {
    const p = vtx(x!, y!)
    const [cx, cy, at] = CRANE[i]!
    // the wing tips are the middles of the top and left edges
    const cz = at + (i === 1 ? beat : i === 4 ? -beat : 0)
    p.x += (w / 2 + cx * size + fly * 1.5 * w - p.x) * folded
    p.y += (h / 2 + cy * size - fly * 0.9 * h - p.y) * folded
    p.z = (cz * size - fly * 0.8 * EYE * h) * folded
    return p
  })
  // each edge's middle is a ridge from the page's middle, a corner on either side of it
  const tris = [
    [5, 1],
    [1, 6],
    [6, 2],
    [2, 7],
    [7, 3],
    [3, 8],
    [8, 4],
    [4, 5],
  ].map(([b, c]) => ({ a: v[0]!, b: v[b!]!, c: v[c!]! }))
  paintMesh(ctx, prev, mirrored({ v, tris }, w, flip), w, h, { wash: 0.2, light: 0.5 })
}

function airplane(
  ctx: Ctx,
  prev: Img,
  next: Img,
  u: number,
  w: number,
  h: number,
  flip: boolean,
): void {
  ctx.drawImage(next, 0, 0)
  // the nose is at the right: its two corners fold in to the middle line
  const nose = Math.min(h / 2, w / 2)
  const cell = nose / 4
  const xs: number[] = []
  for (let x = w; x > cell / 2; x -= cell) xs.unshift(x)
  xs.unshift(0)
  const m = grid(xs, steps(0, h, 8), (_i, j) => j >= 4)
  const stage = (a: number, b: number) => smooth(span(u, a, b))
  const corners = LAID * stage(0, 0.28)
  fold(m, w, h / 2, w - nose, 0, corners, u >= 0.28)
  fold(m, w - nose, h, w, h / 2, corners, u >= 0.28)
  if (u >= 0.28) {
    // the body drops between the wings, which stay level
    const keel = 1.35 * stage(0.28, 0.5)
    fold(m, w, h / 2, 0, h / 2, keel)
    fold(m, 0, h / 2, w, h / 2, keel)
    fold(m, w, h / 4, 0, h / 4, -keel)
    fold(m, 0, (h * 3) / 4, w, (h * 3) / 4, -keel)
  }
  const fly = span(u, 0.42, 1)
  if (fly > 0) {
    const e = fly * fly
    const bank = smooth(Math.min(1, fly * 2.5))
    carry(
      m,
      [w / 2, h / 2, 0],
      [
        [[1, 0, 0], 0.75 * bank],
        [[0, 0, 1], -0.22 * bank],
      ],
      [e * 2.9 * w, -e * 0.6 * h, -e * EYE * h * 0.8],
    )
  }
  paintMesh(ctx, prev, mirrored(m, w, flip), w, h, { wash: 0.6, light: 1 })
}

function hexagon(ctx: Ctx, cx: number, cy: number, r: number): void {
  for (let k = 0; k < 6; k++) {
    const a = (Math.PI / 3) * k
    if (k) ctx.lineTo(cx + r * Math.cos(a), cy + r * Math.sin(a))
    else ctx.moveTo(cx + r * Math.cos(a), cy + r * Math.sin(a))
  }
  ctx.closePath()
}

function diamond(ctx: Ctx, cx: number, cy: number, r: number): void {
  ctx.moveTo(cx - r, cy)
  ctx.lineTo(cx, cy - r)
  ctx.lineTo(cx + r, cy)
  ctx.lineTo(cx, cy + r)
  ctx.closePath()
}

/** Centres of the cells that tile the page: hexagons of radius r, or diamonds of half-width r. */
function cellCentres(w: number, h: number, r: number, hex: boolean): Array<[number, number]> {
  const stepX = hex ? r * 1.5 : r
  const stepY = hex ? r * Math.sqrt(3) : 2 * r
  const out: Array<[number, number]> = []
  for (let c = 0; c * stepX < w + r; c++)
    for (let k = 0; k * stepY < h + stepY; k++)
      out.push([c * stepX, k * stepY + (c % 2 ? stepY / 2 : 0)])
  return out
}

function honeycomb(ctx: Ctx, prev: Img, next: Img, u: number, w: number, h: number): void {
  ctx.fillStyle = '#000'
  ctx.fillRect(0, 0, w, h)
  // the page left breaks into cells that shrink away as the view closes in and turns; the
  // page entered grows back out of cells the other way round
  const first = u < 0.5
  const a = first ? u / 0.5 : (1 - u) / 0.5
  const r = w / 18
  const far = Math.hypot(w, h) / 2
  ctx.save()
  ctx.translate(w / 2, h / 2)
  ctx.rotate((first ? -1 : 1) * 0.18 * smooth(a))
  ctx.scale(1 + 0.6 * smooth(a), 1 + 0.6 * smooth(a))
  ctx.translate(-w / 2, -h / 2)
  ctx.beginPath()
  cellCentres(w, h, r, true).forEach(([cx, cy], i) => {
    const wait = 0.6 * rnd(i, first ? 1 : 2) + 0.4 * (1 - Math.hypot(cx - w / 2, cy - h / 2) / far)
    const size = 1 - span(a, 0.55 * wait, 0.55 * wait + 0.45)
    if (size > 0) hexagon(ctx, cx, cy, r * 1.02 * size)
  })
  ctx.clip()
  ctx.drawImage(first ? prev : next, 0, 0)
  ctx.restore()
}

function glitter(
  ctx: Ctx,
  prev: Img,
  next: Img,
  v: TransitionVariant | null,
  u: number,
  w: number,
  h: number,
): void {
  const name = v ?? 'hexagonsFromLeft'
  const hex = !name.startsWith('diamonds')
  const across = name.endsWith('FromLeft') || name.endsWith('FromRight')
  const along = (x: number, y: number) =>
    name.endsWith('FromLeft')
      ? x
      : name.endsWith('FromRight')
        ? 1 - x
        : name.endsWith('FromTop')
          ? y
          : 1 - y
  const r = w / 44
  const shape = hex ? hexagon : diamond
  ctx.drawImage(prev, 0, 0)
  const turning: Array<[number, number, number, number]> = []
  ctx.save()
  ctx.beginPath()
  cellCentres(w, h, r, hex).forEach(([cx, cy], i) => {
    const wait = clamp(along(cx / w, cy / h)) * 0.85 + rnd(i, 1) * 0.15
    const q = span(u, wait * 0.8, wait * 0.8 + 0.2)
    if (q >= 1) shape(ctx, cx, cy, r * 1.02)
    else if (q > 0) turning.push([cx, cy, q, i])
  })
  ctx.clip()
  ctx.drawImage(next, 0, 0)
  ctx.restore()
  // each cell turns over like a sequin: edge-on half-way, where it catches the light
  for (const [cx, cy, q, i] of turning) {
    const s = Math.abs(Math.cos(Math.PI * q))
    ctx.save()
    ctx.fillStyle = '#000'
    ctx.beginPath()
    shape(ctx, cx, cy, r * 1.02)
    ctx.fill()
    ctx.translate(cx, cy)
    ctx.scale(across ? Math.max(0.02, s) : 1, across ? 1 : Math.max(0.02, s))
    ctx.translate(-cx, -cy)
    ctx.beginPath()
    shape(ctx, cx, cy, r * 1.02)
    ctx.clip()
    ctx.drawImage(q < 0.5 ? prev : next, 0, 0)
    ctx.globalAlpha = (1 - s) ** 2 * (0.35 + 0.65 * rnd(i, 2))
    ctx.fillStyle = '#fff'
    ctx.fillRect(cx - r * 1.1, cy - r * 1.1, r * 2.2, r * 2.2)
    ctx.restore()
  }
}

/**
 * One frame of a simulated transition at raw progress u. At 0 it is the page left and at 1
 * the page entered, each laid down whole.
 */
export function drawMesh(
  ctx: Ctx,
  prev: Img,
  next: Img,
  kind: MeshKind,
  variant: TransitionVariant | null,
  u: number,
  w: number,
  h: number,
): void {
  ctx.save()
  ctx.globalAlpha = 1
  if (u <= 0) ctx.drawImage(prev, 0, 0)
  else if (u >= 1) ctx.drawImage(next, 0, 0)
  else
    switch (kind) {
      case 'pageCurl':
      case 'peelOff':
        turnPage(ctx, prev, next, kind, variant, u, w, h)
        break
      case 'drape':
        drape(ctx, prev, next, u, w, h, variant === 'right')
        break
      case 'prestige':
        whisk(ctx, prev, next, u, w, h)
        break
      case 'wind':
        wind(ctx, prev, next, u, w, h, variant === 'left')
        break
      case 'curtains':
        curtains(ctx, prev, next, u, w, h)
        break
      case 'ripple':
        ripple(ctx, prev, next, variant, u, w, h)
        break
      case 'vortex':
        vortex(ctx, prev, next, variant, u, w, h)
        break
      case 'shred':
        shred(ctx, prev, next, variant, u, w, h)
        break
      case 'fracture':
        fracture(ctx, prev, next, u, w, h)
        break
      case 'crush':
        crush(ctx, prev, next, u, w, h)
        break
      case 'origami':
        origami(ctx, prev, next, u, w, h, variant === 'left')
        break
      case 'airplane':
        airplane(ctx, prev, next, u, w, h, variant === 'left')
        break
      case 'honeycomb':
        honeycomb(ctx, prev, next, u, w, h)
        break
      case 'glitter':
        glitter(ctx, prev, next, variant, u, w, h)
        break
    }
  ctx.restore()
}
