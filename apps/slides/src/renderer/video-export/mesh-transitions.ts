/**
 * The transitions PowerPoint plays as a simulation: paper that curls and folds, cloth, shards
 * and flying pieces. A frame is the page cut into textured triangles, each moved in space,
 * seen through the camera of spatial-transitions.ts and painted far to near on the 2-D canvas.
 * Every number comes from the progress alone, so a frame is the same on every machine.
 * Drape, Shred, Prestige, Crush, Origami, Vortex, Fracture, Airplane and Page Curl Single follow
 * a movie PowerPoint for Mac exported; the rest were not measured.
 */
import type { TransitionVariant } from '../../shared/ipc'
import { affineThrough, scratchFor } from './spatial-transitions'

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
  /** Painted after every face of a lower rank, wherever it lies */
  rank?: number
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
  /** The light every face has lost, however it lies */
  dim?: number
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
    .sort((p, q) => (p.t.rank ?? 0) - (q.t.rank ?? 0) || p.d - q.d || p.i - q.i)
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
    const tone = (look.light ? (facing(t) - 1) * look.light : 0) - (look.dim ?? 0)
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

/** When Page Curl Double's leaf lies flat on the far side, in progress. */
export const BOOK_DOWN = 0.8
const BOOK_LAG = 1.4
/** How high the leaf stands for its length: PowerPoint's arch stays low over the page. */
const BOOK_RISE = 0.55

/**
 * A book's leaf turning over its spine at x = `spine`: the sheet beyond it leaves the spine at
 * `lead` (0 flat where it lay, pi flat on the far side) and its free edge trails by `lag`, so the
 * leaf arches.
 */
export function bookLeaf(m: Mesh, spine: number, lead: number, lag: number): Mesh {
  const len = Math.max(...m.v.map((p) => p.x)) - spine
  const k = lag / (len || 1)
  for (const p of m.v) {
    const s = p.x - spine
    if (s <= 0) continue
    if (k < 1e-6) {
      p.x = spine + s * Math.cos(lead)
      p.z = BOOK_RISE * s * Math.sin(lead)
    } else {
      p.x = spine + (Math.sin(lead) - Math.sin(lead - k * s)) / k
      p.z = (BOOK_RISE * (Math.cos(lead - k * s) - Math.cos(lead))) / k
    }
  }
  return m
}

/** How far round the spine Page Curl Double's leaf has come and how far its free edge trails, at progress u. */
export function bookTurn(u: number): { lead: number; lag: number } {
  const lead = Math.PI * (1 - (1 - clamp(u / BOOK_DOWN)) ** 1.6)
  // the edge cannot trail below the page it lifts from; it catches up as the leaf comes down
  const lag = Math.min(lead, BOOK_LAG) * (1 - smooth(span(u, 0.55, BOOK_DOWN)))
  return { lead, lag }
}

function turnBook(
  ctx: Ctx,
  prev: Img,
  next: Img,
  u: number,
  w: number,
  h: number,
  flip: boolean,
): void {
  ctx.drawImage(next, 0, 0)
  if (u >= BOOK_DOWN) return
  const mx = (x: number) => (flip ? w - x : x)
  // the half that does not turn stays until the leaf comes down on it
  clipped(ctx, prev, [
    [mx(0), 0],
    [mx(w / 2), 0],
    [mx(w / 2), h],
    [mx(0), h],
  ])
  const { lead, lag } = bookTurn(u)
  const leaf = mirrored(bookLeaf(bands(w / 2, w, h, 0, 64), w / 2, lead, lag), w, flip)
  paintMesh(ctx, prev, leaf, w, h, { back: next, mirror: w, light: 0.5 })
}

function turnPage(
  ctx: Ctx,
  prev: Img,
  next: Img,
  v: TransitionVariant | null,
  u: number,
  w: number,
  h: number,
): void {
  const flip = v === 'right'
  const mx = (x: number) => (flip ? w - x : x)
  const q = smooth(u)
  const alpha = 0.6
  // a loose page keeps its roll until it is gone
  const r = h * 0.2
  const nx = Math.cos(alpha)
  const ny = Math.sin(alpha)
  const from = w * nx + h * ny
  const c = from + (-r - 2 - from) * q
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

/** When Page Curl Single's page starts to lift and when the last of it has left, in progress. */
export const LEAF_SPAN = [0.15, 0.75] as const

/**
 * A page drawn off over its left edge. It runs flat as far as a foot, a fixed way in from that
 * edge, and from there climbs toward the viewer, steeper the further it has come; `slid` is how
 * much of its width has passed its starting place, `lift` how far the climb has risen (0..1).
 * The sheet keeps its length.
 */
export function leaf(m: Mesh, len: number, lift: number, slid: number): Mesh {
  const foot = 0.52 * len * lift
  const n = 48
  const dr = (foot + slid * len) / n || 1
  const path: Array<[number, number]> = [[0, 0]]
  for (let i = 0; i < n; i++) {
    const r = (i + 0.5) * dr
    const angle = lift * Math.min(1.3, 0.5 * (1 - Math.exp(-r / (0.03 * len))) + r / len)
    const [x, z] = path[i]!
    path.push([x + dr * Math.cos(angle), z + dr * Math.sin(angle)])
  }
  for (const p of m.v) {
    const at = p.sx - slid * len
    p.x = at
    if (at >= foot) continue
    const k = Math.min(n - 1e-9, (foot - at) / dr)
    const [x0, z0] = path[Math.floor(k)]!
    const [x1, z1] = path[Math.floor(k) + 1]!
    p.x = foot - (x0 + (x1 - x0) * (k % 1))
    p.z = z0 + (z1 - z0) * (k % 1)
  }
  return m
}

function turnLeaf(
  ctx: Ctx,
  prev: Img,
  next: Img,
  u: number,
  w: number,
  h: number,
  flip: boolean,
): void {
  if (u <= LEAF_SPAN[0] || u >= LEAF_SPAN[1]) {
    ctx.drawImage(u <= LEAF_SPAN[0] ? prev : next, 0, 0)
    return
  }
  ctx.drawImage(next, 0, 0)
  const lift = smooth(span(u, LEAF_SPAN[0], 0.45))
  const slid = 4.4 * Math.max(0, u - 0.25) ** 2 * w
  const eye = EYE * h
  const seen = (p: Vtx) => w / 2 + ((p.x - w / 2) * eye) / (eye - p.z)
  // only the climb is a mesh: what still lies flat is the page moved along, and what has
  // climbed out of sight is left out
  const lifted = Math.min(w, slid + 0.52 * w * lift)
  const page = leaf(
    grid(steps(Math.max(0, lifted - 0.8 * w), lifted, 16), steps(0, h, 3)),
    w,
    lift,
    slid / w,
  )
  page.tris = page.tris.filter((t) => Math.max(seen(t.a), seen(t.b), seen(t.c)) > 0)
  const free = lifted < w ? w - slid : seen(page.v[page.v.length - 1]!)
  const rise = lifted < w ? 0 : page.v[page.v.length - 1]!.z
  const mx = (x: number) => (flip ? w - x : x)
  const shade = ctx.createLinearGradient(mx(free), 0, mx(free + 0.04 * w), 0)
  shade.addColorStop(0, `rgba(0,0,0,${0.3 * clamp(1 - (4 * rise) / h)})`)
  shade.addColorStop(1, 'rgba(0,0,0,0)')
  ctx.fillStyle = shade
  ctx.fillRect(0, 0, w, h)
  if (lifted < w) {
    ctx.save()
    ctx.beginPath()
    ctx.rect(flip ? slid : lifted - slid, 0, w - lifted, h)
    ctx.clip()
    ctx.drawImage(prev, flip ? slid : -slid, 0)
    ctx.restore()
  }
  paintMesh(ctx, prev, mirrored(page, w, flip), w, h, { light: 0.2 })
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

/**
 * A piece of Vortex in the air: its cell, where its middle is seen, its size each way, how solid,
 * how far its edges slope (`rise`: down per unit across, `lean`: across per unit down) and how
 * much of its light it has lost.
 */
export interface VortexPiece {
  leaving: boolean
  c: number
  r: number
  x: number
  y: number
  sx: number
  sy: number
  alpha: number
  rise: number
  lean: number
  shade: number
}

export interface VortexFrame {
  cols: number
  rows: number
  /** The cells still (or again) in place, a row at a time: [row, first column, one past the last]. */
  home: { leaving: Array<[number, number, number]>; entering: Array<[number, number, number]> }
  /** Far pieces first. */
  flying: VortexPiece[]
}

/** PowerPoint cuts every page into the same number of pieces: they are slivers on a tall page. */
export const VORTEX_GRID = { cols: 64, rows: 56 }
/**
 * Vortex in progress: the break-up crosses the page in `sweep`, a piece is `loose` on its way out
 * or in, the cloud draws back from `recede` and is gone by `dark`; the page entered shows from
 * `enter`, lands from `land` and its last piece is down at `landed`.
 */
export const VORTEX_TIMES = {
  sweep: 0.238,
  loose: 0.25,
  recede: 0.3,
  dark: 0.52,
  enter: 0.42,
  land: 0.762,
  landed: 0.993,
}
/**
 * How the cloud looks in the air, fitted to PowerPoint's recordings; a pair is [page left, page
 * entered]. The cloud turns about the line across the travel, always the same way round: the left
 * or top of the page left comes toward the viewer, the right or bottom of the page entered, so a
 * choice and its opposite are not mirror images. The turn is `swing` radians, reached at `spin[0]`,
 * held by the page entered until `spin[1]` and let go toward `spin[2]`, each piece `wobble` more
 * or less; `deep` of it moves the cloud in depth, `slope` of the perspective shows in a piece's
 * edges and `near` is how far toward the viewer the nearest pieces stray (page heights). A piece
 * of the page left shrinks with its own time in the air, from `shrink[0]` to `shrink[1]` after it
 * came loose, down to `shrink[2]` of its size; one of the page entered is `grow[2]` of its size
 * until `grow[1]` before it lands, grown by `grow[0]` before, and `full` size on its way down.
 * The page entered is drawn together across the travel by the power `gather` of a piece's size.
 * Neighbours drift `drift[0]` of the shorter side together and each `drift[1]` on its own. The
 * page left fades from `fade`; the page entered shows over `reach` from the side that lands
 * first, or From Right and From Bottom a piece here and there over `late[0]`, each taking
 * `late[1]` to light up. `dim` is the light a piece edge-on has lost, `far` the light lost by one
 * shrunk to nothing.
 */
export const VORTEX_LOOK = {
  swing: [1.075, 0.85],
  spin: [0.165, 0.625, 1.075],
  shrink: [0.2, 0.35, 0.375],
  near: [0.35, 0.9],
  deep: [0.25, 0.9],
  wobble: [0.19, 0.263],
  dim: [0.11, 0],
  far: [0.6, 0.125],
  fade: 0.463,
  reach: 0.03,
  late: [0.18, 0.12],
  full: 1.3,
  drift: [0.07, 0.14],
  gather: 0.1,
  grow: [0.03, 0.44, 0.25],
  slope: [0.6, 1],
}

/** Where every piece of Vortex is at progress u. */
export function vortexFrame(
  v: TransitionVariant | null,
  u: number,
  w: number,
  h: number,
): VortexFrame {
  const [ox, oy] = SIDE[v ?? 'fromLeft'] ?? [-1, 0]
  const tx = -ox
  const ty = -oy
  const T = VORTEX_TIMES
  const L = VORTEX_LOOK
  const m = Math.min(w, h)
  const eye = EYE * h
  const { cols, rows } = VORTEX_GRID
  const tw = w / cols
  const th = h / rows
  const frame: VortexFrame = { cols, rows, home: { leaving: [], entering: [] }, flying: [] }
  const depth: number[] = []
  for (const leaving of [true, false]) {
    if (leaving ? u >= T.dark : u <= T.enter) continue
    const runs = leaving ? frame.home.leaving : frame.home.entering
    const n = leaving ? 0 : 1
    const toward = leaving ? -1 : 1
    const swing =
      L.swing[n]! *
      (leaving ? smooth(span(u, 0.03, L.spin[0]!)) : 1 - smooth(span(u, L.spin[1]!, L.spin[2]!)))
    const fade = leaving ? 1 - span(u, L.fade, T.dark) : 1
    const late = tx + ty < 0
    const reach = late ? L.late[0]! : L.reach
    const lit = late ? L.late[1]! : 0.04
    for (let r = 0; r < rows; r++) {
      let start = -1
      for (let c = 0; c <= cols; c++) {
        const i = r * cols + c
        const hx = (c + 0.5) * tw
        const hy = (r + 0.5) * th
        // 0 on the side named: the old page breaks up from there, and the new one settles there last
        const along = tx ? (tx > 0 ? hx / w : 1 - hx / w) : ty > 0 ? hy / h : 1 - hy / h
        const jitter = rnd(i, 3) * 0.012
        // how long the piece has been in the air, or has left to fly
        const t = leaving
          ? u - along * T.sweep - jitter
          : T.landed - along * (T.landed - T.land) - jitter - u
        const q = c === cols ? 1 : clamp(t / T.loose)
        if (q <= 0) {
          if (start < 0) start = c
          continue
        }
        if (start >= 0) runs.push([r, start, c])
        start = -1
        if (c === cols) continue
        const shown = T.enter + (late ? rnd(i, 5) : 1 - along) * reach
        const alpha = leaving ? fade : span(u, shown, shown + lit)
        if (alpha < 0.02) continue
        // off quickly, home gently
        const e = (smooth(q) + 1 - (1 - q) ** 2) / 2
        // a piece is smaller the longer it has flown, or has yet to fly
        const small = leaving
          ? 1 - (1 - L.shrink[2]!) * span(t, L.shrink[0]!, L.shrink[1]!)
          : 1 - (1 - L.grow[2]!) * span(t, L.grow[0]!, L.grow[1]!)
        // neighbours drift off together, each a little its own way
        const clump = Math.floor(r / 5) * 131 + Math.floor(c / 5)
        const drift = (salt: number) =>
          e * m * (L.drift[0]! * (rnd(clump, salt) - 0.5) + L.drift[1]! * (rnd(i, salt + 2) - 0.5))
        const px = hx - w / 2 + drift(11)
        const py = hy - h / 2 + drift(12)
        const a = tx ? px : py
        const b = (tx ? py : px) * (leaving ? 1 : small ** L.gather)
        const turned = e * (swing + L.wobble[n]! * (2 * rnd(i, 7) - 1))
        const cos = Math.cos(turned)
        const sin = Math.sin(turned) * toward
        const z = a * sin * L.deep[n]! + e * L.near[n]! * h * rnd(i, 6) ** 4
        if (z > eye * 0.8) continue
        const k = eye / (eye - z)
        const sa = a * k
        const sb = b * k
        const x = w / 2 + (tx ? sa : sb)
        const y = h / 2 + (tx ? sb : sa)
        const size = k * small * (leaving ? 1 : 1 + (L.full - 1) * e)
        if (x < -tw * size || x > w + tw * size || y < -th * size || y > h + th * size) continue
        // the far end of a turned piece is seen smaller: the piece is narrower and its edges slope
        const narrow = cos + (sa / eye) * sin
        const slope = clamp(Math.abs(narrow)) < 0.06 ? 0 : (L.slope[n]! * (sb / eye) * sin) / narrow
        frame.flying.push({
          leaving,
          c,
          r,
          x,
          y,
          sx: size * (tx ? Math.max(0.06, Math.abs(narrow)) : 1),
          sy: size * (tx ? 1 : Math.max(0.06, Math.abs(narrow))),
          alpha,
          rise: tx ? Math.max(-1, Math.min(1, slope)) : 0,
          lean: tx ? 0 : Math.max(-1, Math.min(1, slope)),
          shade: clamp(
            L.dim[n]! * Math.abs(Math.sin(turned)) + L.far[n]! * (1 - Math.min(1, k) * small),
          ),
        })
        depth.push(k)
      }
    }
  }
  const order = frame.flying.map((_, i) => i).sort((p, q) => depth[p]! - depth[q]! || p - q)
  frame.flying = order.map((i) => frame.flying[i]!)
  return frame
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
  const f = vortexFrame(v, u, w, h)
  const tw = w / f.cols
  const th = h / f.rows
  ctx.fillStyle = '#000'
  ctx.fillRect(0, 0, w, h)
  for (const [img, runs] of [
    [prev, f.home.leaving],
    [next, f.home.entering],
  ] as const) {
    if (!runs.length) continue
    ctx.save()
    ctx.beginPath()
    for (const [r, from, to] of runs) ctx.rect(from * tw, r * th, (to - from) * tw, th + 0.5)
    ctx.clip()
    ctx.drawImage(img, 0, 0)
    ctx.restore()
  }
  for (const p of f.flying) {
    const pw = tw * p.sx
    const ph = th * p.sy
    if (pw < 0.3 || ph < 0.3) continue
    ctx.save()
    ctx.transform(1, p.rise, p.lean, 1, p.x, p.y)
    ctx.globalAlpha = p.alpha
    ctx.drawImage(p.leaving ? prev : next, p.c * tw, p.r * th, tw, th, -pw / 2, -ph / 2, pw, ph)
    if (p.shade > 0.02) {
      ctx.globalAlpha = p.alpha * p.shade
      ctx.fillRect(-pw / 2, -ph / 2, pw, ph)
    }
    ctx.restore()
  }
  ctx.globalAlpha = 1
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

/**
 * Origami's sheet: the page's middle, the middles of its top and bottom edges, the four points a
 * sixth in from the corners on those edges (clockwise from top left), the waist under the left
 * and right of them, the corners (clockwise from top left), the middles of the sides, and the
 * point the neck is creased at.
 */
const SHEET = [
  [0.5, 0.5],
  [0.5, 0],
  [0.5, 1],
  [0.17, 0],
  [0.83, 0],
  [0.83, 1],
  [0.17, 1],
  [0.17, 0.5],
  [0.83, 0.5],
  [0, 0],
  [1, 0],
  [1, 1],
  [0, 1],
  [0, 0.5],
  [1, 0.5],
  [0.665, 0.25],
] as const
const NET_X = [0, 0.17, 0.5, 0.83, 1]
const NET_Y = [0, 0.5, 1]
const NET = [
  [9, 3, 1, 4, 10],
  [13, 7, 0, 8, 14],
  [12, 6, 2, 5, 11],
] as const
/** The strips outside the waist are folded back first: this far round, the page drawn back this much. */
const STRIP = 0.17
const STRIP_TURN = 1.2
const TUCK_LIFT = -0.05
/**
 * Where those points are from the sheet's middle, in page widths and heights (z toward the viewer
 * in shorter sides): pinched at the waist, then the crane. PowerPoint folds in the page's own
 * shape, so the bird is taller and narrower on a tall page. The tail is the lower left triangle
 * between the middle and the bottom edge, the far wing the upper left quarter, the neck the top
 * edge right of the middle, the near wing the lower right quarter with the strip beside it
 * folded over its tip.
 */
const PINCHED: V3[] = [
  [0.0, 0.0, 0.08],
  [0.1, -0.27, 0],
  [0.0, 0.44, 0.06],
  [-0.2, -0.42, 0],
  [0.27, -0.4, 0],
  [0.31, 0.5, 0.1],
  [-0.31, 0.44, 0.06],
  [-0.17, -0.06, 0],
  [0.24, -0.03, 0],
  [-0.1, -0.38, -0.05],
  [0.27, -0.4, 0],
  [0.31, 0.5, 0.1],
  [-0.18, 0.4, 0],
  [-0.05, -0.03, -0.05],
  [0.24, -0.03, 0],
  [0.135, -0.2, 0.04],
]
const CRANE: V3[] = [
  [0.008, -0.096, 0.15],
  [0.217, 0.03, -0.05],
  [-0.04, 0.316, 0.02],
  [-0.066, -0.329, 0.1],
  [0.352, -0.115, -0.05],
  [0.103, 0.349, 0.05],
  [-0.34, 0.24, 0],
  [-0.118, 0.224, -0.12],
  [0.099, 0.04, 0.02],
  [-0.01, -0.226, -0.1],
  [0.17, 0.14, 0],
  [0.065, 0.2, 0.25],
  [-0.197, 0.196, -0.06],
  [-0.065, 0.03, -0.15],
  [0.087, 0.078, 0.05],
  [0.19, 0.095, 0],
]
/** How far the points of the near wing and of the far wing go on the down stroke. */
const NEAR_STROKE: Record<number, V3> = {
  5: [0.04, 0.28, 0.25],
  8: [0.11, 0.19, 0.1],
  10: [0.105, -0.08, 0],
  11: [0.2, 0.21, 0],
  14: [0.11, 0.19, 0.1],
}
const FAR_STROKE: Record<number, V3> = {
  0: [0, 0.1, 0],
  3: [0, 0.25, 0],
  9: [0, 0.25, 0],
}
/** How far the tail reaches back when the bird pitches. */
const TAIL_REACH: V3 = [-0.035, 0, 0]
/** When the page starts to fold, has its strips behind it, is pinched and is the crane. */
export const CRANE_FOLD = [0.03, 0.06, 0.09, 0.17] as const
/**
 * The crane's way for the Right option: progress, its middle in page widths and heights, its
 * size, how far the near and the far wing are through the down stroke, how far it has banked
 * and pitched.
 */
export const CRANE_PATH = [
  [0, 0.5, 0.5, 1, 0, 0, 0, 0],
  [0.09, 0.5, 0.5, 1, 0, 0, 0, 0],
  [0.15, 0.51, 0.47, 1, 0, 0, 0, 0],
  [0.3, 0.51, 0.48, 1, 0.2, 0.1, 0, 0],
  [0.35, 0.5, 0.46, 1, 0.6, 0.8, 0, 1],
  [0.4, 0.51, 0.49, 1, 0.6, 0.3, 0, 0],
  [0.5, 0.57, 0.44, 0.96, 1, 1, 0, 0],
  [0.6, 0.75, 0.44, 0.77, 0.8, 0, 0.6, 0],
  [0.7, 0.91, 0.32, 0.62, 0.6, 0, 1, 0],
  [0.78, 0.98, 0.2, 0.5, 0.6, 0.3, 1, 0],
  [0.84, 1.0, 0.1, 0.45, 0.6, 0.3, 1, 0],
  [0.9, 1.16, -0.14, 0.4, 0.6, 0.3, 1, 0],
] as const
export const CRANE_GONE = 0.9
export const CRANE_DIM = 0.12
/** A banked bird turns its faces to the lamp; PowerPoint's stays as dark as it hovered. */
export const CRANE_BANK_DIM = 0.03
const CRANE_LIGHT = 0.25
const BANK: Array<[V3, number]> = [
  [[0, 0, 1], -0.25],
  [[0.96, -0.28, 0], 0.45],
]
/** The faces and their ranks: strips and hidden faces, far wing, breast, neck, tail, near wing, the strip folded over its tip. */
const CRANE_FACES = [
  [9, 3, 7, 0],
  [9, 7, 13, 0],
  [13, 7, 6, 0],
  [13, 6, 12, 0],
  [1, 0, 7, 0],
  [0, 6, 7, 0],
  [3, 1, 7, 1],
  [15, 4, 8, 2],
  [0, 15, 8, 2],
  [4, 10, 8, 3],
  [10, 14, 8, 3],
  [1, 4, 15, 4],
  [0, 1, 15, 4],
  [0, 2, 6, 5],
  [0, 8, 2, 6],
  [8, 5, 2, 6],
  [8, 14, 11, 7],
  [8, 11, 5, 7],
] as const
/** Each face cut this many times along a side while the page folds, so that it bends, not breaks. */
export const CRANE_FINE = 4

/** The curve through (xs, ys) at x: straight where the points lie in line. */
function bend(xs: readonly number[], ys: number[], x: number): number {
  const last = xs.length - 2
  let i = 0
  while (i < last && x > xs[i + 1]!) i++
  const rise = (k: number) => (ys[k + 1]! - ys[k]!) / (xs[k + 1]! - xs[k]!)
  const slope = (k: number) => {
    if (k === 0) return rise(0)
    if (k === xs.length - 1) return rise(k - 1)
    const before = xs[k]! - xs[k - 1]!
    const after = xs[k + 1]! - xs[k]!
    return (rise(k - 1) * after + rise(k) * before) / (before + after)
  }
  const len = xs[i + 1]! - xs[i]!
  const t = (x - xs[i]!) / len
  const t2 = t * t
  const t3 = t2 * t
  return (
    (2 * t3 - 3 * t2 + 1) * ys[i]! +
    (t3 - 2 * t2 + t) * len * slope(i) +
    (3 * t2 - 2 * t3) * ys[i + 1]! +
    (t3 - t2) * len * slope(i + 1)
  )
}

/** The row of the crane's way at progress u. */
function craneAt(u: number): number[] {
  const k = Math.max(
    1,
    CRANE_PATH.findIndex((row) => row[0] > u),
  )
  const here = CRANE_PATH[k - 1]!
  const next = CRANE_PATH[k] ?? here
  const t = smooth(span(u, here[0], next[0]))
  return here.map((n, i) => n + (next[i]! - n) * t)
}

/** The page left by Origami at progress u: folded into the crane, hovering, then off over the top corner. */
export function crane(u: number, w: number, h: number, flip = false): Mesh {
  const deep = Math.min(w, h)
  const flat = SHEET.map(([x, y]): V3 => [x - 0.5, y - 0.5, 0])
  // the strips turn about their creases as the page draws back, slowly at first
  const tucked = (f: number) =>
    SHEET.map(([x, y]): V3 => {
      const out = x < STRIP ? x - STRIP : x > 1 - STRIP ? x - (1 - STRIP) : 0
      const turn = STRIP_TURN * f
      return [
        x - out - 0.5 + out * Math.cos(turn),
        y - 0.5,
        TUCK_LIFT * f - (Math.abs(out) * Math.sin(turn) * w) / deep,
      ]
    })
  const stage = CRANE_FOLD.findIndex((at) => at > u)
  const done =
    stage < 0 ? 1 : span(u, CRANE_FOLD[Math.max(1, stage) - 1]!, CRANE_FOLD[Math.max(1, stage)]!)
  // the pinched page springs into the crane and settles
  const e = stage === 3 ? 1 - (1 - done) ** 1.5 : smooth(done)
  const poses = [flat, tucked(stage > 1 ? 1 : e ** 3), PINCHED, CRANE]
  const from = poses[stage < 0 ? 3 : Math.max(2, stage) - 1]!
  const to = poses[stage < 0 ? 3 : Math.max(1, stage)]!
  const [, cx, cy, size, near, far, bank, pitch] = craneAt(u)
  const pose = SHEET.map((_, i): V3 => {
    const a = from[i]!
    const b = to[i]!
    const beat = (c: number) =>
      (NEAR_STROKE[i]?.[c] ?? 0) * near! +
      (FAR_STROKE[i]?.[c] ?? 0) * far! +
      (i === 6 ? TAIL_REACH[c]! * pitch! : 0)
    return [0, 1, 2].map((c) => a[c]! + (b[c]! - a[c]!) * e + beat(c)) as V3
  })
  const put = (x: number, y: number, at: V3): Vtx => {
    const p = vtx(x * w, y * h)
    p.x = w * (cx! + at[0] * size!)
    p.y = h * (cy! + at[1] * size!)
    p.z = deep * at[2] * size!
    return p
  }
  const v = SHEET.map(([x, y], i) => put(x, y, pose[i]!))
  const tris: Tri[] = []
  const folding = u > CRANE_FOLD[0] && u < CRANE_FOLD[3]
  // the strips turn on a sharp crease, the pinch bends one smooth sheet, then the crane's creases
  const crisp =
    u < CRANE_FOLD[2]
      ? 1 - smooth(span(u, CRANE_FOLD[1], (CRANE_FOLD[1] + CRANE_FOLD[2]) / 2))
      : smooth(span(u, CRANE_FOLD[2], CRANE_FOLD[3]))
  const curved = (x: number, y: number, c: number) =>
    bend(
      NET_Y,
      NET.map((row) =>
        bend(
          NET_X,
          row.map((i) => pose[i]![c]!),
          x,
        ),
      ),
      y,
    )
  // the layers are the crane's: until the pinch the strips lie behind by their depth alone
  const layered = u >= CRANE_FOLD[2]
  for (const [a, b, c, order] of CRANE_FACES) {
    const rank = layered ? order : 0
    if (!folding) {
      tris.push({ a: v[a]!, b: v[b]!, c: v[c]!, rank })
      continue
    }
    const n = CRANE_FINE
    const at = (i: number, j: number): Vtx => {
      const wa = i / n
      const wb = j / n
      const wc = 1 - wa - wb
      const mix = (of: (p: number) => number) => of(a) * wa + of(b) * wb + of(c) * wc
      const x = mix((p) => SHEET[p]![0])
      const y = mix((p) => SHEET[p]![1])
      const p = put(
        x,
        y,
        [0, 1, 2].map((d) => {
          const facet = mix((q) => pose[q]![d]!)
          return facet * crisp + curved(x, y, d) * (1 - crisp)
        }) as V3,
      )
      v.push(p)
      return p
    }
    const rows = Array.from({ length: n + 1 }, (_, i) =>
      Array.from({ length: n + 1 - i }, (_, j) => at(i, j)),
    )
    for (let i = 0; i < n; i++)
      for (let j = 0; j + i < n; j++) {
        tris.push({ a: rows[i]![j]!, b: rows[i + 1]![j]!, c: rows[i]![j + 1]!, rank })
        if (i + j + 1 < n)
          tris.push({ a: rows[i + 1]![j]!, b: rows[i + 1]![j + 1]!, c: rows[i]![j + 1]!, rank })
      }
  }
  const m = { v, tris }
  if (bank)
    carry(
      m,
      [cx! * w, cy! * h, 0],
      BANK.map(([axis, angle]) => [axis, angle * bank]),
      [0, 0, 0],
    )
  return mirrored(m, w, flip)
}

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
  if (u >= CRANE_GONE) return
  // PowerPoint's bird is a shade darker than the page it was folded from, whichever way it faces
  const dim =
    CRANE_DIM * smooth(span(u, CRANE_FOLD[1], CRANE_FOLD[3] - 0.03)) +
    CRANE_BANK_DIM * Math.sqrt(craneAt(u)[6]!)
  paintMesh(ctx, prev, crane(u, w, h, flip), w, h, { wash: 0.85, light: CRANE_LIGHT, dim })
}

/**
 * Airplane's body from the fold to the throw. A row is a moment of the progress: the turn in the
 * page's plane, the nose tipped away from the viewer, the bank, where the nose is seen (in page
 * widths and heights) and how deep (in page heights), and how far the dart is folded.
 */
const FLIGHT = [
  [0, 0, 0, 0, 0.5, 0, 0, 0],
  [0.29, 0.45, 0.35, 0.25, 0.55, 0.2, -0.55, 0],
  [0.46, 1, 0.85, 0, 0.52, 0.42, -0.25, 1],
  [0.79, 1, 0.9, 0, 0.48, 0.48, -0.2, 1],
  [0.93, 0.6, 1.3, 0, 0.94, -0.41, -2.2, 1],
] as const
/** The page shape the rows above were read from. */
const FLIGHT_ASPECT = 4 / 3
/** Where the two cuts from the middle of the top edge meet the bottom edge, in page widths. */
const WING_FOOT = 0.1

/** The body of the dart: the triangle under the nose, cut along the rays its folds run on. */
export function dartBody(w: number, h: number): Mesh {
  const m: Mesh = { v: [], tris: [] }
  const rays = 8
  const rows = 8
  for (let i = 0; i <= rows; i++)
    for (let j = 0; j <= rays; j++) {
      const foot = w * (WING_FOOT + ((1 - 2 * WING_FOOT) * j) / rays)
      m.v.push(vtx(w / 2 + ((foot - w / 2) * i) / rows, (h * i) / rows))
    }
  const at = (i: number, j: number) => m.v[i * (rays + 1) + j]!
  for (let j = 0; j < rays; j++) {
    m.tris.push({ a: at(0, j), b: at(1, j + 1), c: at(1, j) })
    for (let i = 1; i < rows; i++)
      m.tris.push(
        { a: at(i, j), b: at(i, j + 1), c: at(i + 1, j + 1) },
        { a: at(i, j), b: at(i + 1, j + 1), c: at(i + 1, j) },
      )
  }
  return m
}

/** The dart as it is folded, held and thrown at progress u, for the Right option. */
export function dart(u: number, w: number, h: number): Mesh {
  // PowerPoint folds and flies the dart in a page of one shape and stretches the picture to the
  // slide: on a tall slide the dart at rest stands steeper and narrower, on a wide one flatter
  const wide = (FLIGHT_ASPECT * h) / w
  const m = flownDart(u, w * wide, h)
  for (const p of m.v) {
    p.sx /= wide
    p.x /= wide
  }
  return m
}

function flownDart(u: number, w: number, h: number): Mesh {
  const last = FLIGHT[FLIGHT.length - 1]!
  const k = Math.max(
    1,
    FLIGHT.findIndex((row) => row[0] > u),
  )
  const from = FLIGHT[k - 1]!
  const to = FLIGHT[k] ?? last
  const t = span(u, from[0], to[0])
  const e = to === last ? t : smooth(t)
  const [, turn, tipped, bank, nx, ny, nz, folded] = from.map((v, i) => v + (to[i]! - v) * e)
  const m = dartBody(w, h)
  if (folded! > 0) {
    // the two leaves by the middle line stand toward the viewer as the keel: the page's face is
    // the dart's underside, and the two outer leaves lie out as its wings
    const keel = -1.2 * folded!
    const foot = (j: number) => w * (WING_FOOT + ((1 - 2 * WING_FOOT) * j) / 4)
    fold(m, w / 2, 0, w / 2, h, keel)
    fold(m, w / 2, h, w / 2, 0, keel)
    fold(m, w / 2, 0, foot(1), h, -keel)
    fold(m, foot(3), h, w / 2, 0, -keel)
  }
  const along: V3 = [Math.sin(turn!), -Math.cos(turn!), 0]
  const across: V3 = [Math.cos(turn!), Math.sin(turn!), 0]
  const eye = EYE * h
  const depth = nz! * h
  const near = (eye - depth) / eye
  carry(
    m,
    [w / 2, 0, 0],
    [
      [[0, 0, 1], turn!],
      [across, tipped!],
      [spin(along, across, tipped!), bank!],
    ],
    [(nx! - 0.5) * w * near, h / 2 + (ny! - 0.5) * h * near, depth],
  )
  return m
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
  if (u >= FLIGHT[FLIGHT.length - 1]![0]) return
  // what lies outside the two cuts slides off sideways, gathering speed
  const slide = 2.1 * w * (u < 0.12 ? (u * u) / 0.24 : u - 0.06)
  if (slide < w / 2) {
    const side = (to: -1 | 1) => {
      const [a, b, c, d] = [vtx(0, 0), vtx(w / 2, 0), vtx(WING_FOOT * w, h), vtx(0, h)]
      for (const p of [a, b, c, d]) {
        if (to > 0) p.sx = w - p.sx
        p.x = p.sx + to * slide
      }
      return [
        { a, b, c },
        { a, b: c, c: d },
      ]
    }
    paintMesh(ctx, prev, { v: [], tris: [...side(-1), ...side(1)] }, w, h)
  }
  paintMesh(ctx, prev, mirrored(dart(u, w, h), w, flip), w, h, { wash: 0.2, light: 0.35 })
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
        if (variant === 'singleLeft' || variant === 'singleRight')
          turnLeaf(ctx, prev, next, u, w, h, variant === 'singleRight')
        else turnBook(ctx, prev, next, u, w, h, variant === 'doubleRight')
        break
      case 'peelOff':
        turnPage(ctx, prev, next, variant, u, w, h)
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
