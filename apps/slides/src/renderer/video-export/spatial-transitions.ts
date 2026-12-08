/**
 * The transitions PowerPoint plays with the two pages as rigid cards in space: each frame is
 * a handful of textured quads under one perspective camera, drawn on the 2-D canvas as
 * narrow affine strips. No GL context is involved, so every frame is the same on every machine.
 */
import type { TransitionVariant } from '../../shared/ipc'

export type Vec3 = [number, number, number]

export type SpatialKind =
  | 'cube'
  | 'box'
  | 'rotate'
  | 'orbit'
  | 'flip'
  | 'doors'
  | 'window'
  | 'switch'
  | 'gallery'
  | 'conveyor'
  | 'ferrisWheel'
  | 'zoom'
  | 'flyThrough'
  | 'fallOver'

type Ease = 'inOut' | 'in' | 'out' | 'linear'

interface Motion {
  /** Eye distance from the screen plane; the slide is 2 units tall there */
  eye: number
  ease: Ease
  /** How dark a face seen edge-on gets (0 none, 1 black) */
  shade: number
  /** Angle turned, degrees */
  turn?: number
  /** How far the pages draw back mid-way */
  pull?: number
  /** Radius of the ring the pages ride, in half-pages; 1 is a cube */
  radius?: number
  /** Space between neighbouring pages, as a fraction of a page */
  gap?: number
  /** Sideways travel, in half-widths */
  side?: number
  /** How far behind the screen a page starts or ends */
  far?: number
  /** How far in front of the screen a page starts or ends */
  near?: number
  /** In-plane lean, degrees */
  roll?: number
  /** How dark the page underneath starts */
  dim?: number
  /** How far the plane the pages ride in leans its lower half toward the viewer, degrees */
  tilt?: number
  /** How far below the page the hub of its wheel sits, degrees round the wheel */
  drop?: number
}

/**
 * One row per kind. The orbit, window, conveyor, ferrisWheel and flyThrough rows, with the
 * timings in spatialScene, follow frames of PowerPoint's own playback; the rest were not measured.
 */
export const SPATIAL_MOTION: Record<SpatialKind, Motion> = {
  cube: { eye: 3, ease: 'inOut', shade: 0.55, turn: 90, radius: 1, pull: 0.45 },
  rotate: { eye: 3, ease: 'inOut', shade: 0.55, turn: 90, radius: 1, pull: 0.45 },
  box: { eye: 3, ease: 'inOut', shade: 0.55, turn: 90, radius: 1, pull: 0 },
  orbit: { eye: 3, ease: 'inOut', shade: 0.55, turn: 90, radius: 1, pull: 1 },
  flip: { eye: 3, ease: 'inOut', shade: 0.5, turn: 180, pull: 0.8 },
  doors: { eye: 3, ease: 'inOut', shade: 0.4, turn: 90, far: 2.5 },
  window: { eye: 3, ease: 'linear', shade: 0.4, turn: 90, near: 2.2, far: 3.4 },
  switch: { eye: 3, ease: 'inOut', shade: 0.4, turn: 35, side: 0.6, far: 1.6 },
  gallery: { eye: 3, ease: 'inOut', shade: 0.4, turn: 25, gap: 0.08, pull: 0.9 },
  conveyor: { eye: 3, ease: 'linear', shade: 0.4, turn: 12, gap: 0, pull: 0.5 },
  ferrisWheel: { eye: 3, ease: 'inOut', shade: 0, turn: 34, radius: 8, tilt: 45, drop: 12 },
  zoom: { eye: 3, ease: 'inOut', shade: 0, near: 1.6, far: 4.5 },
  flyThrough: { eye: 3, ease: 'inOut', shade: 0, near: 2.4, far: 3 },
  fallOver: { eye: 3, ease: 'in', shade: 0.35, turn: 90, roll: 12, dim: 0.4 },
}

/** Fly Through In as measured; its other options keep the row above. */
const FLY_IN = { near: 2.6, far: 4 }

export const SPATIAL_KINDS = Object.keys(SPATIAL_MOTION) as SpatialKind[]

export const isSpatial = (kind: string): kind is SpatialKind => kind in SPATIAL_MOTION

/** A page, or a part of one, as a parallelogram in space: x right, y down, z toward the viewer. */
export interface Quad {
  page: 'prev' | 'next'
  /** Top-left corner, and the edges from it to the top-right and bottom-left ones */
  o: Vec3
  eu: Vec3
  ev: Vec3
  /** The part of the page shown: u0 v0 u1 v1 as fractions */
  src: [number, number, number, number]
  alpha: number
  /** Black laid over it, on top of what its turn gives */
  dim: number
}

type Move = (p: Vec3) => Vec3
type Pt = [number, number]
const RAD = Math.PI / 180
const clamp = (v: number) => Math.min(1, Math.max(0, v))

const EASES: Record<Ease, (t: number) => number> = {
  inOut: (t) => t * t * (3 - 2 * t),
  in: (t) => t * t,
  out: (t) => 1 - (1 - t) * (1 - t),
  linear: (t) => t,
}
/** 0 before a, 1 after b, eased between. */
const ramp = (u: number, a: number, b: number) => EASES.inOut(clamp((u - a) / (b - a)))
const backOut = (t: number) => 1 + 2.70158 * Math.pow(t - 1, 3) + 1.70158 * Math.pow(t - 1, 2)

/** Turn by `deg` about the line through `c` along the axis; a positive turn about y sends the right side away. */
export function turn(axis: 'x' | 'y' | 'z', deg: number, c: Vec3 = [0, 0, 0]): Move {
  const s = Math.sin(deg * RAD)
  const k = Math.cos(deg * RAD)
  return ([px, py, pz]) => {
    const x = px - c[0]
    const y = py - c[1]
    const z = pz - c[2]
    if (axis === 'y') return [c[0] + x * k + z * s, py, c[2] - x * s + z * k]
    if (axis === 'x') return [px, c[1] + y * k - z * s, c[2] + y * s + z * k]
    return [c[0] + x * k - y * s, c[1] + x * s + y * k, pz]
  }
}

const shift =
  (dx: number, dy: number, dz: number): Move =>
  ([x, y, z]) => [x + dx, y + dy, z + dz]

const sub = (a: Vec3, b: Vec3): Vec3 => [a[0] - b[0], a[1] - b[1], a[2] - b[2]]

/** The page (or `src` of it) where it rests on the screen plane, then carried through `moves`. */
function card(
  page: Quad['page'],
  aspect: number,
  moves: Move[],
  o: { src?: Quad['src']; alpha?: number; dim?: number } = {},
): Quad {
  const src = o.src ?? [0, 0, 1, 1]
  const at = (u: number, v: number): Vec3 =>
    moves.reduce<Vec3>((p, m) => m(p), [(2 * u - 1) * aspect, 2 * v - 1, 0])
  const tl = at(src[0], src[1])
  return {
    page,
    o: tl,
    eu: sub(at(src[2], src[1]), tl),
    ev: sub(at(src[0], src[3]), tl),
    src,
    alpha: clamp(o.alpha ?? 1),
    dim: clamp(o.dim ?? 0),
  }
}

type Side = 'fromRight' | 'fromLeft' | 'fromTop' | 'fromBottom'

/**
 * The pages as neighbours on a ring turning by one step: seen from outside (a cube when
 * the radius is 1) or from within it.
 */
function ring(
  m: Motion,
  p: number,
  aspect: number,
  side: Side,
  inside: boolean,
  stepDeg: number,
): Quad[] {
  const across = side === 'fromRight' || side === 'fromLeft'
  const axis = across ? 'y' : 'x'
  const half = across ? aspect : 1
  const view = inside ? -1 : 1
  // toward the right face about y, toward the bottom face about x
  const toward = (side === 'fromRight' || side === 'fromTop' ? 1 : -1) * view
  const hub: Vec3 = [0, 0, -view * half * (m.radius ?? 1)]
  const back = shift(0, 0, -(m.pull ?? 0) * half * Math.sin(Math.PI * p))
  return [
    card('prev', aspect, [turn(axis, -toward * p * stepDeg, hub), back]),
    card('next', aspect, [turn(axis, toward * (1 - p) * stepDeg, hub), back]),
  ]
}

/**
 * The page left splits in two leaves hinged on their outer edges, each turned by `open`
 * (positive toward the viewer) and then carried through `after`.
 */
function leaves(
  next: Quad,
  aspect: number,
  across: boolean,
  open: number,
  after: Move[] = [],
  alpha = 1,
): Quad[] {
  const leaf = (axis: 'x' | 'y', deg: number, hinge: Vec3, src: Quad['src']) =>
    card('prev', aspect, [turn(axis, deg, hinge), ...after], { src, alpha })
  return across
    ? [
        next,
        leaf('x', open, [0, -1, 0], [0, 0, 1, 0.5]),
        leaf('x', -open, [0, 1, 0], [0, 0.5, 1, 1]),
      ]
    : [
        next,
        leaf('y', -open, [-aspect, 0, 0], [0, 0, 0.5, 1]),
        leaf('y', open, [aspect, 0, 0], [0.5, 0, 1, 1]),
      ]
}

/** The quads of the frame at raw progress u, for a slide `aspect` wide and 1 tall. */
export function spatialScene(
  kind: SpatialKind,
  variant: TransitionVariant | null,
  u: number,
  aspect: number,
): Quad[] {
  const m = SPATIAL_MOTION[kind]
  const p = EASES[m.ease](clamp(u))
  const arch = Math.sin(Math.PI * p)
  const dir = variant === 'right' || variant === 'fromRight' ? 1 : -1
  const side: Side =
    variant === 'fromLeft' || variant === 'fromTop' || variant === 'fromBottom'
      ? variant
      : 'fromRight'
  switch (kind) {
    case 'cube':
    case 'rotate':
      return ring(m, p, aspect, side, false, m.turn!)
    case 'box':
    case 'orbit':
      return ring(m, p, aspect, side, true, m.turn!)
    case 'conveyor': {
      // three beats: the belt draws back and turns a little, runs one page along, comes forward
      const from = side === 'fromLeft' ? -1 : 1
      const span = 2 * aspect * (1 + m.gap!)
      const along = ramp(u, 0.34, 0.7)
      const belt = [
        turn('y', -from * m.turn! * ramp(u, 0, 0.3) * (1 - ramp(u, 0.6, 1))),
        shift(0, 0, -m.pull! * ramp(u, 0, 0.3) * (1 - ramp(u, 0.5, 0.9))),
      ]
      return [
        card('prev', aspect, [shift(-from * along * span, 0, 0), ...belt]),
        card('next', aspect, [shift(from * (1 - along) * span, 0, 0), ...belt]),
      ]
    }
    case 'flip': {
      const back = shift(0, 0, -m.pull! * aspect * arch)
      const angle = dir * p * m.turn!
      return [
        card('prev', aspect, [turn('y', angle), back]),
        card('next', aspect, [turn('y', angle + 180), back]),
      ]
    }
    case 'doors':
      return leaves(
        card('next', aspect, [shift(0, 0, -m.far! * (1 - p))]),
        aspect,
        variant === 'horizontal',
        m.turn! * p,
      )
    case 'window': {
      // the viewer goes through: the leaves swing away while they come up and fade, gone at 0.6
      const t = clamp(u / 0.6)
      const arrive = clamp(u / 0.72) ** 2
      return leaves(
        card('next', aspect, [shift(0, 0, -m.far! * (1 - arrive))], { alpha: p }),
        aspect,
        variant === 'horizontal',
        -m.turn! * t * t,
        [shift(0, 0, m.near! * t * t)],
        1 - t ** 3,
      )
    }
    case 'switch': {
      const lean = turn('y', dir * m.turn! * arch)
      const out = m.side! * aspect * arch
      return [
        card('prev', aspect, [lean, shift(-dir * out, 0, -m.far! * p)]),
        card('next', aspect, [lean, shift(dir * out, 0, -m.far! * (1 - p))]),
      ]
    }
    case 'gallery': {
      const span = 2 * aspect * (1 + m.gap!)
      const hang = [turn('y', dir * m.turn! * arch), shift(0, 0, -m.pull! * arch)]
      return [
        card('prev', aspect, [shift(-dir * p * span, 0, 0), ...hang]),
        card('next', aspect, [shift(dir * (1 - p) * span, 0, 0), ...hang]),
      ]
    }
    case 'ferrisWheel': {
      // the wheel stands to one side, and the plane it turns in leans toward the viewer:
      // a page comes down from far above and leaves below, close by
      const from = side === 'fromLeft' ? -1 : 1
      const hub: Vec3 = [
        -from * m.radius! * Math.cos(m.drop! * RAD),
        m.radius! * Math.sin(m.drop! * RAD),
        0,
      ]
      const ride = (deg: number): Move[] => {
        const spin = turn('z', from * deg, hub)
        const down = spin([0, 0, 0])[1]
        return [
          spin,
          shift(0, -down * (1 - Math.cos(m.tilt! * RAD)), down * Math.sin(m.tilt! * RAD)),
        ]
      }
      // a wide page reaches further toward the hub: it waits further round the wheel, where
      // none of it shows over the top edge, and is on its way down by half-time
      const clear = 9 * aspect * (1 - ramp(u, 0.3, 0.5))
      return [
        card('prev', aspect, ride(m.turn! * p)),
        card('next', aspect, ride(-m.turn! * (1 - ramp(u, 0.3, 1)) - clear)),
      ]
    }
    case 'zoom':
    case 'flyThrough': {
      const inward = variant !== 'out' && variant !== 'outWithBounce'
      const bounce = variant === 'inWithBounce' || variant === 'outWithBounce'
      if (kind === 'flyThrough' && inward && !bounce) {
        // the page left is past the viewer a little after half-way
        const t = clamp(u) / 0.6
        const land = (2 * p + Math.sin((Math.PI / 2) * clamp(u))) / 3
        return [
          card('prev', aspect, [shift(0, 0, FLY_IN.near * t * t)], { alpha: 1.1 * (1 - u) }),
          card('next', aspect, [shift(0, 0, -FLY_IN.far * (1 - land))], { alpha: clamp(u) }),
        ]
      }
      const land = bounce ? backOut(clamp(u)) : p
      const shown = kind === 'zoom' ? p : clamp(p * 1.5)
      const leave = inward ? m.near! * p : -m.far! * p
      const enter = (inward ? -m.far! : m.near!) * (1 - land)
      return [
        card('prev', aspect, [shift(0, 0, leave)], { alpha: 1 - p }),
        card('next', aspect, [shift(0, 0, enter)], { alpha: shown }),
      ]
    }
    case 'fallOver': {
      const fall = variant === 'right' ? 1 : -1
      return [
        card('next', aspect, [], { dim: m.dim! * (1 - p) }),
        card('prev', aspect, [
          turn('x', -m.turn! * p, [0, 1, 0]),
          turn('z', fall * m.roll! * p, [fall * aspect, 1, 0]),
        ]),
      ]
    }
  }
}

/** Where the eye sees a point: x and y on the screen plane (slide half-heights), and its distance ahead. */
export function project(p: Vec3, eye: number): Vec3 {
  const ahead = eye - p[2]
  const k = eye / ahead
  return [p[0] * k, p[1] * k, ahead]
}

/** How the projected point moves per unit along each edge of the quad, at (s, t). */
export function slopes(q: Quad, eye: number, s: number, t: number): [Pt, Pt] {
  const x = q.o[0] + q.eu[0] * s + q.ev[0] * t
  const y = q.o[1] + q.eu[1] * s + q.ev[1] * t
  const d = eye - (q.o[2] + q.eu[2] * s + q.ev[2] * t)
  const along = (e: Vec3): Pt => [
    (eye * (e[0] * d + x * e[2])) / (d * d),
    (eye * (e[1] * d + y * e[2])) / (d * d),
  ]
  return [along(q.eu), along(q.ev)]
}

const NEAREST = 0.05
const FLAT = 1e-9
const MAX_STRIPS = 320
// how far, in pixels, a strip's two sides may differ in length: half of it is the step between strips
const STRIP_STEP = 1
const OVERLAP = 1

export interface QuadMesh {
  /** The part of the quad in front of the eye, as fractions along its two edges */
  s: [number, number]
  t: [number, number]
  /** Pieces along each edge: one where the distance does not change */
  nu: number
  nv: number
}

const FULL: [number, number] = [0, 1]

function ahead(lo: number, slope: number): [number, number] | null {
  const cut = (NEAREST - lo) / slope
  const range: [number, number] = slope > 0 ? [Math.max(0, cut), 1] : [0, Math.min(1, cut)]
  return range[1] - range[0] > 1e-6 ? range : null
}

/**
 * How a quad is cut into affine pieces for a frame `height` pixels tall, or null when the
 * eye cannot see it.
 */
export function quadMesh(q: Quad, eye: number, height = 360): QuadMesh | null {
  const d0 = eye - q.o[2]
  const du = -q.eu[2]
  const dv = -q.ev[2]
  // seen from behind: the cross product of the edges points at the viewer when it faces them
  const n: Vec3 = [
    q.eu[1] * q.ev[2] - q.eu[2] * q.ev[1],
    q.eu[2] * q.ev[0] - q.eu[0] * q.ev[2],
    q.eu[0] * q.ev[1] - q.eu[1] * q.ev[0],
  ]
  const facing = n[0] * -q.o[0] + n[1] * -q.o[1] + n[2] * d0
  if (!(facing > FLAT)) return null
  const alongU = Math.abs(du) >= FLAT
  const alongV = Math.abs(dv) >= FLAT
  // a quad leaning both ways is not cut at the eye: it is left out once it reaches it
  if (alongU === alongV && Math.min(d0, d0 + du, d0 + dv, d0 + du + dv) < NEAREST) return null
  const s = alongU && !alongV ? ahead(d0, du) : FULL
  const t = alongV && !alongU ? ahead(d0, dv) : FULL
  if (!s || !t) return null
  const at = (u: number, v: number) =>
    project(
      [
        q.o[0] + q.eu[0] * u + q.ev[0] * v,
        q.o[1] + q.eu[1] * u + q.ev[1] * v,
        q.o[2] + q.eu[2] * u + q.ev[2] * v,
      ],
      eye,
    )
  const span = (a: Vec3, b: Vec3) => (Math.hypot(a[0] - b[0], a[1] - b[1]) * height) / 2
  const pieces = (a: number, b: number) =>
    Math.min(MAX_STRIPS, Math.max(1, Math.ceil(Math.abs(a - b) / STRIP_STEP)))
  return {
    s,
    t,
    nu: alongU
      ? pieces(span(at(s[0], t[0]), at(s[0], t[1])), span(at(s[1], t[0]), at(s[1], t[1])))
      : 1,
    nv: alongV
      ? pieces(span(at(s[0], t[0]), at(s[1], t[0])), span(at(s[0], t[1]), at(s[1], t[1])))
      : 1,
  }
}

/** Black over a face for how far it has turned from the viewer. */
export function turnShade(q: Quad, shade: number): number {
  const n = [
    q.eu[1] * q.ev[2] - q.eu[2] * q.ev[1],
    q.eu[2] * q.ev[0] - q.eu[0] * q.ev[2],
    q.eu[0] * q.ev[1] - q.eu[1] * q.ev[0],
  ]
  const len = Math.hypot(n[0]!, n[1]!, n[2]!)
  return len > 0 ? shade * (1 - Math.abs(n[2]!) / len) : 0
}

type Affine = [number, number, number, number, number, number]

/** The canvas transform that carries three source points onto three drawn ones. */
export function affineThrough(src: [Pt, Pt, Pt], dst: [Pt, Pt, Pt]): Affine | null {
  const [[x0, y0], [x1, y1], [x2, y2]] = src
  const det = (x1 - x0) * (y2 - y0) - (x2 - x0) * (y1 - y0)
  if (Math.abs(det) < 1e-12) return null
  const solve = (u0: number, u1: number, u2: number): [number, number, number] => {
    const a = ((u1 - u0) * (y2 - y0) - (u2 - u0) * (y1 - y0)) / det
    const c = ((u2 - u0) * (x1 - x0) - (u1 - u0) * (x2 - x0)) / det
    return [a, c, u0 - a * x0 - c * y0]
  }
  const [a, c, e] = solve(dst[0][0], dst[1][0], dst[2][0])
  const [b, d, f] = solve(dst[0][1], dst[1][1], dst[2][1])
  return [a, b, c, d, e, f]
}

function trace(ctx: CanvasRenderingContext2D, pts: Pt[]): void {
  ctx.beginPath()
  pts.forEach(([x, y], i) => (i ? ctx.lineTo(x, y) : ctx.moveTo(x, y)))
  ctx.closePath()
}

/** Farthest first; quads at one distance keep the order the scene gave them. */
export function paintOrder(quads: Quad[], eye: number): Quad[] {
  const far = (q: Quad) => {
    const cx = q.o[0] + (q.eu[0] + q.ev[0]) / 2
    const cy = q.o[1] + (q.eu[1] + q.ev[1]) / 2
    const cz = q.o[2] + (q.eu[2] + q.ev[2]) / 2
    return Math.hypot(cx, cy, eye - cz)
  }
  return quads
    .map((q, i) => ({ q, i, d: far(q) }))
    .sort((a, b) => (Math.abs(a.d - b.d) < 1e-9 ? a.i - b.i : b.d - a.d))
    .map((e) => e.q)
}

let scratch: { canvas: HTMLCanvasElement | OffscreenCanvas; ctx: CanvasRenderingContext2D } | null =
  null

/** A second canvas of the frame's size, cleared; null where there is none to be had. */
export function scratchFor(
  ctx: CanvasRenderingContext2D,
  w: number,
  h: number,
): CanvasRenderingContext2D | null {
  if (!scratch) {
    const doc = (ctx.canvas as HTMLCanvasElement | undefined)?.ownerDocument
    const canvas = doc
      ? doc.createElement('canvas')
      : typeof OffscreenCanvas !== 'undefined'
        ? new OffscreenCanvas(w, h)
        : null
    const made = canvas?.getContext('2d') as CanvasRenderingContext2D | null | undefined
    if (!canvas || !made) return null
    scratch = { canvas, ctx: made }
  }
  if (scratch.canvas.width !== w || scratch.canvas.height !== h) {
    scratch.canvas.width = w
    scratch.canvas.height = h
  } else scratch.ctx.clearRect(0, 0, w, h)
  return scratch.ctx
}

function drawQuad(
  target: CanvasRenderingContext2D,
  img: CanvasImageSource,
  q: Quad,
  m: Motion,
  w: number,
  h: number,
): void {
  const mesh = quadMesh(q, m.eye, h)
  if (!mesh || q.alpha <= 0) return
  const [u0, v0, u1, v1] = q.src
  const drawn = (s: number, t: number): Pt => {
    const [x, y] = project(
      [
        q.o[0] + q.eu[0] * s + q.ev[0] * t,
        q.o[1] + q.eu[1] * s + q.ev[1] * t,
        q.o[2] + q.eu[2] * s + q.ev[2] * t,
      ],
      m.eye,
    )
    return [w / 2 + (x * h) / 2, h / 2 + (y * h) / 2]
  }
  const pixel = (s: number, t: number): Pt => [(u0 + (u1 - u0) * s) * w, (v0 + (v1 - v0) * t) * h]
  const { s, t, nu, nv } = mesh
  const whole =
    u0 === 0 && v0 === 0 && u1 === 1 && v1 === 1 && s[1] - s[0] === 1 && t[1] - t[0] === 1
  const sAt = (i: number) => s[0] + ((s[1] - s[0]) * i) / nu
  const tAt = (j: number) => t[0] + ((t[1] - t[0]) * j) / nv
  // strips overlap, so a see-through face is put together opaque and laid down once
  const layer = q.alpha < 1 && nu * nv > 1 ? scratchFor(target, w, h) : null
  const ctx = layer ?? target
  const alpha = layer ? 1 : q.alpha
  ctx.save()
  if (layer) layer.globalCompositeOperation = 'source-over'
  ctx.globalAlpha = alpha
  for (let j = 0; j < nv; j++)
    for (let i = 0; i < nu; i++) {
      // each piece is the camera's map straightened at its middle: exact on a face square to
      // the eye, and off by under a pixel at the ends of a strip this narrow
      const ends = [
        drawn(sAt(i), tAt(j)),
        drawn(sAt(i + 1), tAt(j)),
        drawn(sAt(i + 1), tAt(j + 1)),
        drawn(sAt(i), tAt(j + 1)),
      ]
      const xs = ends.map((p) => p[0])
      const ys = ends.map((p) => p[1])
      if (
        Math.max(...xs) < -OVERLAP ||
        Math.min(...xs) > w + OVERLAP ||
        Math.max(...ys) < -OVERLAP ||
        Math.min(...ys) > h + OVERLAP
      )
        continue
      const sc = (sAt(i) + sAt(i + 1)) / 2
      const tc = (tAt(j) + tAt(j + 1)) / 2
      const mid = drawn(sc, tc)
      const [ds, dt] = slopes(q, m.eye, sc, tc)
      const at = affineThrough(
        [pixel(sc, tc), pixel(sc + 1, tc), pixel(sc, tc + 1)],
        [
          mid,
          [mid[0] + (ds[0] * h) / 2, mid[1] + (ds[1] * h) / 2],
          [mid[0] + (dt[0] * h) / 2, mid[1] + (dt[1] * h) / 2],
        ],
      )
      if (!at) continue
      ctx.save()
      ctx.transform(...at)
      if (whole && nu === 1 && nv === 1) ctx.drawImage(img, 0, 0)
      else {
        // a little of its neighbours too, or the joints show as lines
        const [ax, ay] = pixel(sAt(i), tAt(j))
        const [bx, by] = pixel(sAt(i + 1), tAt(j + 1))
        const x0 = Math.max(0, Math.min(ax, bx) - OVERLAP)
        const y0 = Math.max(0, Math.min(ay, by) - OVERLAP)
        const x1 = Math.min(w, Math.max(ax, bx) + OVERLAP)
        const y1 = Math.min(h, Math.max(ay, by) + OVERLAP)
        ctx.drawImage(img, x0, y0, x1 - x0, y1 - y0, x0, y0, x1 - x0, y1 - y0)
      }
      ctx.restore()
    }
  const dark = clamp(turnShade(q, m.shade) + q.dim)
  if (dark > 0) {
    ctx.globalAlpha = dark * alpha
    ctx.fillStyle = '#000'
    trace(ctx, [drawn(s[0], t[0]), drawn(s[1], t[0]), drawn(s[1], t[1]), drawn(s[0], t[1])])
    ctx.fill()
  }
  ctx.restore()
  if (layer) {
    target.save()
    target.globalAlpha = q.alpha
    target.drawImage(layer.canvas, 0, 0)
    target.restore()
  }
}

/** One frame of a spatial transition over black. */
export function drawSpatial(
  ctx: CanvasRenderingContext2D,
  prev: CanvasImageSource,
  next: CanvasImageSource,
  kind: SpatialKind,
  variant: TransitionVariant | null,
  u: number,
  w: number,
  h: number,
  /** the pages are content over a background already drawn: no black behind them, no shading on them */
  overBackdrop = false,
): void {
  const m = overBackdrop ? { ...SPATIAL_MOTION[kind], shade: 0 } : SPATIAL_MOTION[kind]
  ctx.save()
  ctx.globalAlpha = 1
  if (!overBackdrop) {
    ctx.fillStyle = '#000'
    ctx.fillRect(0, 0, w, h)
  }
  for (const q of paintOrder(spatialScene(kind, variant, u, w / h), m.eye))
    drawQuad(ctx, q.page === 'prev' ? prev : next, q, m, w, h)
  ctx.restore()
}
