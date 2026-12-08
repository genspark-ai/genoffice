/**
 * The 3-D stage of a chart: the camera a c:view3D describes, the solids that stand on the
 * stage and the order they are painted in. Everything here is geometry; the chart builder
 * lays the stage out and turns the faces into paths.
 */

export type Vec3 = [x: number, y: number, z: number]

/** c:view3D as the file has it; a missing child takes the kind's default below */
export interface View3DInput {
  rotX?: number
  rotY?: number
  rAngAx?: boolean
  perspective?: number
  depthPct?: number
  hPct?: number
}

export interface View3D {
  rotX: number
  rotY: number
  /** Right-angle axes: the front of the stage stays a rectangle and depth leans away */
  rAngAx: boolean
  /** c:perspective, twice the field of view in degrees; 0 is a parallel view */
  perspective: number
  depthPct: number
  /** Height of the stage as a percentage of its width; absent, the stage fills its frame */
  hPct?: number
}

export type Stage3DKind = 'bar' | 'line' | 'area' | 'pie' | 'surface'

/** What a view takes for the children its c:view3D leaves out, per chart kind */
export const VIEW3D_DEFAULTS: Record<Stage3DKind, View3D> = {
  bar: { rotX: 15, rotY: 20, rAngAx: false, perspective: 30, depthPct: 100 },
  line: { rotX: 15, rotY: 20, rAngAx: false, perspective: 30, depthPct: 100 },
  area: { rotX: 15, rotY: 20, rAngAx: false, perspective: 30, depthPct: 100 },
  pie: { rotX: 30, rotY: 0, rAngAx: false, perspective: 30, depthPct: 100 },
  surface: { rotX: 15, rotY: 20, rAngAx: false, perspective: 30, depthPct: 100 },
}

export function resolveView3D(kind: Stage3DKind, input: View3DInput | undefined): View3D {
  const d = VIEW3D_DEFAULTS[kind]
  return {
    rotX: input?.rotX ?? d.rotX,
    rotY: input?.rotY ?? d.rotY,
    rAngAx: input?.rAngAx ?? d.rAngAx,
    perspective: Math.min(Math.max(input?.perspective ?? d.perspective, 0), 240),
    depthPct: Math.min(Math.max(input?.depthPct ?? d.depthPct, 20), 2000),
    ...(input?.hPct != null ? { hPct: Math.min(Math.max(input.hPct, 5), 500) } : {}),
  }
}

/** How much of a face's colour is left, by the direction it faces on the stage */
export const FACE_SHADE = {
  front: 1,
  back: 0.55,
  top: 0.76,
  bottom: 0.5,
  right: 0.64,
  left: 0.7,
}

/** How a stage is fitted into the room its frame leaves: the share of the room its projection
 *  takes, and where the slack goes (0 = all after it, 1 = all before it) */
export const STAGE_FIT = {
  bar: { wFill: 0.88, hFill: 0.84, xAlign: 0.42, yAlign: 0.3 },
  barRightAngle: { wFill: 0.97, hFill: 0.94, xAlign: 0.5, yAlign: 0.5 },
  hbar: { wFill: 0.97, hFill: 0.94, xAlign: 0.5, yAlign: 0.5 },
  line: { wFill: 0.97, hFill: 0.95, xAlign: 0.5, yAlign: 0.4 },
  area: { wFill: 0.97, hFill: 0.95, xAlign: 0.5, yAlign: 0.4 },
  /** A plot area the file lays out by hand is filled whole */
  manual: { wFill: 1, hFill: 1, xAlign: 0.5, yAlign: 0.5 },
}

/** The ribbon of a 3-D line: its row along the depth axis, gap included, as a share of a
 *  category slot at 100% depth, and the least and most depth the whole stage may take, in
 *  stage widths */
export const LINE_RIBBON = { rowPerSlot: 0.85, minDepth: 0.2, maxDepth: 1.5 }

/** The slab of a 3-D area: its row along the depth axis, gap included, as a share of the
 *  distance between two categories at 100% depth */
export const AREA_SLAB = { rowPerSlot: 1 }

/** How thick a wall with a c:thickness is drawn, in stage widths per percent */
export const WALL_THICKNESS_PER_PCT = 0.0025

/** A 3-D pie: its thickness in radii at 100% height, the tilt it is held between, the share
 *  of the plot height the solid takes, how dark the rim is where it faces right, the front
 *  and left, and how dark the cut faces are */
export const PIE_SOLID = {
  thickness: 0.27,
  minRotX: 20.5,
  maxRotX: 64,
  hFill: 0.96,
  rim: { right: 0.38, front: 0.52, left: 0.85 },
  cutShade: 0.6,
}

/** A 3-D bubble: how many discs shade it from the rim inwards, how far the rim is mixed
 *  towards black (below 0) and the highlight towards white, and where the highlight sits */
export const SPHERE_SHADING = { discs: 14, rimMix: -0.12, lightMix: 0.85, dx: -0.26, dy: -0.34 }

/** The discs of a shaded sphere of radius `r` about a point */
export function sphereDiscs(
  x: number,
  y: number,
  r: number,
  color: string,
): Array<{ x: number; y: number; r: number; color: string }> {
  const m = /^#([0-9a-f]{6})/i.exec(color)
  const mixed = (mix: number): string => {
    if (!m) return color
    const to = mix < 0 ? 0 : 255
    const k = Math.abs(mix)
    const ch = (i: number) =>
      Math.round(parseInt(m[1]!.slice(i, i + 2), 16) * (1 - k) + to * k)
        .toString(16)
        .padStart(2, '0')
    return `#${ch(0)}${ch(2)}${ch(4)}`
  }
  const { discs, rimMix, lightMix, dx, dy } = SPHERE_SHADING
  return Array.from({ length: discs }, (_, k) => {
    const t = k / (discs - 1)
    const share = 1 - t * 0.92
    return {
      x: x + dx * r * (1 - share),
      y: y + dy * r * (1 - share),
      r: r * share,
      // the light gathers towards the highlight: slowly at the rim, quickly near it
      color: mixed(rimMix + (lightMix - rimMix) * t ** 1.4),
    }
  })
}

/** Degrees of field of view per unit of c:perspective */
export const PERSPECTIVE_FOV_DEG = 1

/** The eye never comes closer than this many stage radii, however wide the field of view */
const MIN_EYE_RADII = 1.25
const ROUND_SIDES = 64

/** How much of its colour a round side keeps across its silhouette, in equal steps from one
 *  edge to the other: left to right on a column, top to bottom on a horizontal bar. A side
 *  that leans back to a tip above it is lit by `tipLift` more per unit its normal points up,
 *  falling off to nothing at the right edge. */
export const ROUND_SHADING = {
  column: [
    0.42, 0.62, 0.72, 0.79, 0.84, 0.9, 0.93, 0.96, 0.98, 1.01, 1.03, 1.04, 1.06, 1.07, 1.06, 1.04,
    1.02, 0.99, 0.94, 0.9, 0.86, 0.8, 0.74, 0.62,
  ],
  bar: [
    0.7, 0.88, 0.97, 1, 1.04, 1.07, 1.1, 1.12, 1.13, 1.15, 1.16, 1.13, 1.08, 1.04, 1.03, 0.98, 0.93,
    0.91, 0.85, 0.78, 0.7, 0.65, 0.53, 0.4,
  ],
  tipLift: 1.6,
}

/** The shade of a round side at `t` of the way across its silhouette; `up` is how far its
 *  normal points up (0 on a cylinder) */
export function roundShade(valueAxis: 0 | 1, t: number, up = 0): number {
  const table = valueAxis === 1 ? ROUND_SHADING.column : ROUND_SHADING.bar
  const at = Math.min(Math.max(t, 0), 1) * table.length - 0.5
  const k = Math.min(Math.max(Math.floor(at), 0), table.length - 2)
  const f = Math.min(Math.max(at - k, 0), 1)
  const flat = table[k]! + (table[k + 1]! - table[k]!) * f
  return flat + ROUND_SHADING.tipLift * up * (1 - Math.min(Math.max(t, 0), 1))
}

/** How far the eye stands from the centre of a stage; 0 for a parallel view */
export function eyeDistance(view: View3D, w: number, h: number, d: number): number {
  const fov = (view.perspective * PERSPECTIVE_FOV_DEG * Math.PI) / 180
  if (view.rAngAx || fov <= 0) return 0
  return (Math.hypot(w, h, d) / 2) * Math.max(1 / Math.tan(fov / 2), MIN_EYE_RADII)
}

export interface Projector {
  /** Screen position of a stage point, y down, about the stage's centre */
  project(p: Vec3): [number, number]
  /** How far a point lies along the line of sight */
  depth(p: Vec3): number
  /** The direction the eye looks along at a point (not normalised) */
  viewAt(p: Vec3): Vec3
  /** Larger for what is painted first along one stage axis */
  farKey(axis: 0 | 1 | 2, coord: number): number
}

/**
 * The camera over a stage `w` wide, `h` high and `d` deep (x right, y up, z away). With
 * right-angle axes depth is a skew; otherwise the stage is turned by rotY, tilted by rotX
 * and seen from a distance the field of view sets.
 */
export function stageProjector(view: View3D, w: number, h: number, d: number): Projector {
  const rad = Math.PI / 180
  const sa = Math.sin(view.rotX * rad)
  const ca = Math.cos(view.rotX * rad)
  const sb = Math.sin(view.rotY * rad)
  const cb = Math.cos(view.rotY * rad)
  const c: Vec3 = [w / 2, h / 2, d / 2]
  if (view.rAngAx) {
    const dir: Vec3 = [-sb, -sa, 1]
    return {
      project: (p) => [p[0] - c[0] + (p[2] - c[2]) * sb, -(p[1] - c[1]) - (p[2] - c[2]) * sa],
      depth: (p) => p[2] - c[2],
      viewAt: () => dir,
      farKey: (axis, coord) => dir[axis] * coord,
    }
  }
  const dir: Vec3 = [-sb * ca, -sa, cb * ca]
  const depth = (p: Vec3) =>
    (p[0] - c[0]) * dir[0] + (p[1] - c[1]) * dir[1] + (p[2] - c[2]) * dir[2]
  const flat = (p: Vec3): [number, number] => {
    const x = p[0] - c[0]
    const y = p[1] - c[1]
    const z = p[2] - c[2]
    return [x * cb + z * sb, -y * ca + x * sa * sb - z * sa * cb]
  }
  const eyeDist = eyeDistance(view, w, h, d)
  if (!eyeDist) {
    return { project: flat, depth, viewAt: () => dir, farKey: (axis, coord) => dir[axis] * coord }
  }
  const eye: Vec3 = [c[0] - dir[0] * eyeDist, c[1] - dir[1] * eyeDist, c[2] - dir[2] * eyeDist]
  return {
    project: (p) => {
      const [x, y] = flat(p)
      const k = eyeDist / (eyeDist + depth(p))
      return [x * k, y * k]
    },
    depth,
    viewAt: (p) => [p[0] - eye[0], p[1] - eye[1], p[2] - eye[2]],
    farKey: (axis, coord) => Math.abs(coord - eye[axis]),
  }
}

export interface FittedStage {
  w: number
  h: number
  d: number
  /** Stage point to chart px */
  at(p: Vec3): [number, number]
  cam: Projector
}

/**
 * Sizes a stage of the given depth (in widths) so its projection fills `fit` of the room
 * and places it there. Without a fixed height the stage grows as tall as the room lets it.
 */
export function fitStage(
  view: View3D,
  depthPerW: number,
  room: { x: number; y: number; w: number; h: number },
  fit: { wFill: number; hFill: number; xAlign: number; yAlign: number },
): FittedStage {
  const bounds = (hPerW: number) => {
    const cam = stageProjector(view, 1, hPerW, depthPerW)
    let x0 = Infinity
    let x1 = -Infinity
    let y0 = Infinity
    let y1 = -Infinity
    for (const x of [0, 1])
      for (const y of [0, hPerW])
        for (const z of [0, depthPerW]) {
          const [sx, sy] = cam.project([x, y, z])
          x0 = Math.min(x0, sx)
          x1 = Math.max(x1, sx)
          y0 = Math.min(y0, sy)
          y1 = Math.max(y1, sy)
        }
    return { x0, y0, pw: x1 - x0, ph: y1 - y0 }
  }
  const targetW = Math.max(room.w * fit.wFill, 10)
  const targetH = Math.max(room.h * fit.hFill, 10)
  let hPerW: number
  if (view.hPct != null) hPerW = view.hPct / 100
  else {
    let lo = 0.02
    let hi = 20
    for (let i = 0; i < 40; i++) {
      const mid = (lo + hi) / 2
      const b = bounds(mid)
      if (b.ph / b.pw > targetH / targetW) hi = mid
      else lo = mid
    }
    hPerW = (lo + hi) / 2
  }
  const b = bounds(hPerW)
  const scale = Math.min(targetW / b.pw, targetH / b.ph)
  const w = scale
  const h = hPerW * scale
  const d = depthPerW * scale
  const cam = stageProjector(view, w, h, d)
  const offX = room.x + (room.w - b.pw * scale) * fit.xAlign - b.x0 * scale
  const offY = room.y + (room.h - b.ph * scale) * fit.yAlign - b.y0 * scale
  return {
    w,
    h,
    d,
    cam,
    at: (p) => {
      const [sx, sy] = cam.project(p)
      return [offX + sx, offY + sy]
    },
  }
}

export type BarShape3D = 'box' | 'cylinder' | 'cone' | 'coneToMax' | 'pyramid' | 'pyramidToMax'

export interface Face3D {
  pts: Vec3[]
  /** Share of the solid's colour this face keeps */
  shade: number
  /** A face of a round side: its seams with the next faces are closed with a hairline */
  round?: boolean
}

const sub = (a: Vec3, b: Vec3): Vec3 => [a[0] - b[0], a[1] - b[1], a[2] - b[2]]
const dot = (a: Vec3, b: Vec3) => a[0] * b[0] + a[1] * b[1] + a[2] * b[2]
const cross = (a: Vec3, b: Vec3): Vec3 => [
  a[1] * b[2] - a[2] * b[1],
  a[2] * b[0] - a[0] * b[2],
  a[0] * b[1] - a[1] * b[0],
]
const centroid = (pts: Vec3[]): Vec3 => {
  const s: Vec3 = [0, 0, 0]
  for (const p of pts) {
    s[0] += p[0]
    s[1] += p[1]
    s[2] += p[2]
  }
  return [s[0] / pts.length, s[1] / pts.length, s[2] / pts.length]
}

/** The normal of a flat face, pointing away from `inside` */
function outwardNormal(pts: Vec3[], inside: Vec3): Vec3 | null {
  let n: Vec3 = [0, 0, 0]
  for (let i = 0; i < pts.length; i++) {
    const a = pts[i]!
    const b = pts[(i + 1) % pts.length]!
    const c = pts[(i + 2) % pts.length]!
    const m = cross(sub(b, a), sub(c, b))
    if (Math.hypot(...m) > Math.hypot(...n)) n = m
  }
  const len = Math.hypot(...n)
  if (len < 1e-9) return null
  n = [n[0] / len, n[1] / len, n[2] / len]
  return dot(n, sub(centroid(pts), inside)) < 0 ? [-n[0], -n[1], -n[2]] : n
}

export function shadeOfNormal(n: Vec3): number {
  const s = FACE_SHADE
  return (
    n[0] * n[0] * (n[0] > 0 ? s.right : s.left) +
    n[1] * n[1] * (n[1] > 0 ? s.top : s.bottom) +
    n[2] * n[2] * (n[2] > 0 ? s.back : s.front)
  )
}

export interface SolidSpec {
  shape: BarShape3D
  /** The axis the bar's value runs along: 1 for a column, 0 for a horizontal bar */
  valueAxis: 0 | 1
  /** Centre of the footprint across the value axis: along the category axis, and in depth */
  across: number
  depth: number
  /** Half the footprint along the category axis and in depth */
  halfAcross: number
  halfDepth: number
  /** The two ends along the value axis, with how much of the footprint is left at each */
  from: number
  to: number
  scaleFrom: number
  scaleTo: number
}

/**
 * The faces of one bar that the eye sees, in an order that paints correctly on its own:
 * end caps first, then the sides, the one facing the front last.
 */
export function solidFaces(spec: SolidSpec, cam: Projector): Face3D[] {
  const round = spec.shape === 'cylinder' || spec.shape === 'cone' || spec.shape === 'coneToMax'
  // across, depth offsets of the footprint's outline; a box lists back, left, right, front
  const outline: Array<[number, number]> = round
    ? Array.from({ length: ROUND_SIDES }, (_, i) => {
        const t = (i / ROUND_SIDES) * Math.PI * 2 + Math.PI / 2
        return [Math.cos(t), Math.sin(t)] as [number, number]
      })
    : [
        [1, 1],
        [-1, 1],
        [-1, -1],
        [1, -1],
      ]
  const point = (o: [number, number], along: number, scale: number): Vec3 => {
    const a = spec.across + o[0] * spec.halfAcross * scale
    const z = spec.depth + o[1] * spec.halfDepth * scale
    return spec.valueAxis === 1 ? [a, along, z] : [along, a, z]
  }
  const ringFrom = outline.map((o) => point(o, spec.from, spec.scaleFrom))
  const ringTo = outline.map((o) => point(o, spec.to, spec.scaleTo))
  const inside = centroid([...ringFrom, ...ringTo])
  const faces: Face3D[] = []
  const add = (pts: Vec3[], roundAt?: number) => {
    const n = outwardNormal(pts, inside)
    if (!n || dot(n, cam.viewAt(centroid(pts))) >= 0) return
    faces.push(
      roundAt == null
        ? { pts, shade: shadeOfNormal(n) }
        : { pts, shade: roundShade(spec.valueAxis, roundAt, tipUp), round: true },
    )
  }
  // where each point of the wider ring lies across the silhouette, on screen
  const wide = spec.scaleFrom >= spec.scaleTo ? ringFrom : ringTo
  const screen = wide.map((p) => cam.project(p)[spec.valueAxis === 1 ? 0 : 1])
  const lo = Math.min(...screen)
  const width = Math.max(...screen) - lo || 1
  const taper = spec.halfAcross * Math.abs(spec.scaleFrom - spec.scaleTo)
  const tipAbove = spec.valueAxis === 1 && spec.scaleTo < spec.scaleFrom === spec.to > spec.from
  const tipUp = tipAbove ? taper / Math.hypot(taper, spec.to - spec.from) : 0
  if (spec.scaleTo > 1e-6) add(ringTo)
  if (spec.scaleFrom > 1e-6) add(ringFrom)
  // a box's sides in the order back, left, right, front; a round side far faces first
  const sides = outline.map((_, i) => {
    const j = (i + 1) % outline.length
    const pts =
      spec.scaleTo <= 1e-6
        ? [ringFrom[i]!, ringFrom[j]!, ringTo[i]!]
        : spec.scaleFrom <= 1e-6
          ? [ringTo[i]!, ringTo[j]!, ringFrom[i]!]
          : [ringFrom[i]!, ringFrom[j]!, ringTo[j]!, ringTo[i]!]
    return { pts, t: ((screen[i]! + screen[j]!) / 2 - lo) / width }
  })
  if (round) {
    const far = (s: { pts: Vec3[] }) => cam.depth(centroid(s.pts))
    for (const s of [...sides].sort((a, b) => far(b) - far(a))) add(s.pts, s.t)
  } else for (const k of [0, 1, 3, 2]) add(sides[k]!.pts)
  return faces
}

/** A linear gradient as a face is painted with it: stops from 0 to 1 and the angle it runs
 *  at, clockwise from left-to-right */
export interface StageGradient {
  stops: Array<{ pos: number; color: string }>
  angleDeg: number
}

const hexChannels = (color: string): [number, number, number] | null => {
  const m = /^#([0-9a-f]{6})/i.exec(color)
  if (!m) return null
  return [0, 2, 4].map((i) => parseInt(m[1]!.slice(i, i + 2), 16)) as [number, number, number]
}

/** The colour of a gradient at `t` of its run */
export function gradientColorAt(grad: StageGradient, t: number): string {
  const stops = [...grad.stops].sort((a, b) => a.pos - b.pos)
  if (!stops.length) return '#000000'
  if (t <= stops[0]!.pos) return stops[0]!.color
  const last = stops[stops.length - 1]!
  if (t >= last.pos) return last.color
  const k = stops.findIndex((s) => s.pos >= t)
  const a = stops[k - 1]!
  const b = stops[k]!
  const ca = hexChannels(a.color)
  const cb = hexChannels(b.color)
  if (!ca || !cb) return a.color
  const f = (t - a.pos) / (b.pos - a.pos || 1)
  return `#${ca
    .map((v, i) =>
      Math.round(v + (cb[i]! - v) * f)
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')}`
}

/** How many bands a run of `runPx` on screen is cut into so that no step shows: a band every
 *  two px, and no more than the colours between the stops tell apart */
export function gradientBandCount(grad: StageGradient, runPx: number, cap: number): number {
  const stops = [...grad.stops].sort((a, b) => a.pos - b.pos)
  let travel = 0
  for (let i = 1; i < stops.length; i++) {
    const a = hexChannels(stops[i - 1]!.color)
    const b = hexChannels(stops[i]!.color)
    if (a && b) travel += Math.max(...a.map((v, k) => Math.abs(v - b[k]!)))
  }
  return Math.min(Math.max(Math.min(Math.ceil(runPx / 2), Math.ceil(travel / 3)), 2), cap)
}

/**
 * A flat face cut into bands of one colour each along a gradient. The gradient lies in the
 * face as it would on a sheet held upright: down is the stage's down (towards the eye on a
 * level face), right is what the camera sees as right. The faces of a round side share one
 * run across the whole `solid`, so the gradient crosses the silhouette and not each facet;
 * a convex piece of a flat face takes its part of the run over the whole `face`.
 */
export function gradientBands(
  pts: Vec3[],
  cam: Projector,
  grad: StageGradient,
  bands: number,
  solid?: Vec3[],
  face?: Vec3[],
): Array<{ pts: Vec3[]; color: string }> {
  const mid = centroid(pts)
  // a round side is held upright and faces the eye
  const n = solid
    ? cam.viewAt(mid)
    : (outwardNormal(pts, [mid[0], mid[1], mid[2] - 1]) ?? [0, 0, -1])
  const nLen = Math.hypot(...n) || 1
  const unit: Vec3 = [n[0] / nLen, n[1] / nLen, n[2] / nLen]
  const level = Math.abs(unit[1]) > 0.95
  // down in the face: the stage's down, less what of it points out of the face
  const raw: Vec3 = level ? [0, 0, -1] : [0, -1, 0]
  const off = solid ? 0 : dot(raw, unit)
  let down: Vec3 = [raw[0] - unit[0] * off, raw[1] - unit[1] * off, raw[2] - unit[2] * off]
  const len = Math.hypot(...down) || 1
  down = [down[0] / len, down[1] / len, down[2] / len]
  let right = cross(unit, down)
  const rLen = Math.hypot(...right) || 1
  right = [right[0] / rLen, right[1] / rLen, right[2] / rLen]
  const [x0] = cam.project(mid)
  const [x1] = cam.project([mid[0] + right[0], mid[1] + right[1], mid[2] + right[2]])
  if (x1 < x0) right = [-right[0], -right[1], -right[2]]
  const rad = (grad.angleDeg * Math.PI) / 180
  const run = (p: Vec3) => dot(p, right) * Math.cos(rad) + dot(p, down) * Math.sin(rad)
  const along = pts.map(run)
  const extent = (solid ?? face ?? pts).map(run)
  const lo = Math.min(...extent)
  const span = Math.max(...extent) - lo
  if (span < 1e-9 || bands < 2) return [{ pts, color: gradientColorAt(grad, 0.5) }]
  const t = along.map((v) => (v - lo) / span)
  // the part of the face on one side of a level of t
  const clip = (poly: Array<{ p: Vec3; t: number }>, level: number, keepAbove: boolean) => {
    const out: Array<{ p: Vec3; t: number }> = []
    poly.forEach((a, i) => {
      const b = poly[(i + 1) % poly.length]!
      const inA = keepAbove ? a.t >= level : a.t <= level
      const inB = keepAbove ? b.t >= level : b.t <= level
      if (inA) out.push(a)
      if (inA !== inB) {
        const f = (level - a.t) / (b.t - a.t)
        out.push({
          p: [
            a.p[0] + (b.p[0] - a.p[0]) * f,
            a.p[1] + (b.p[1] - a.p[1]) * f,
            a.p[2] + (b.p[2] - a.p[2]) * f,
          ],
          t: level,
        })
      }
    })
    return out
  }
  const whole = pts.map((p, i) => ({ p, t: t[i]! }))
  const out: Array<{ pts: Vec3[]; color: string }> = []
  for (let k = 0; k < bands; k++) {
    const band = clip(clip(whole, k / bands, true), (k + 1) / bands, false)
    if (band.length >= 3)
      out.push({ pts: band.map((v) => v.p), color: gradientColorAt(grad, (k + 0.5) / bands) })
  }
  return out
}

/** How much of its footprint a tapering bar keeps at `value`, between its foot and its tip */
export function taperAt(shape: BarShape3D, value: number, foot: number, tip: number): number {
  if (shape === 'box' || shape === 'cylinder') return 1
  const span = tip - foot
  if (Math.abs(span) < 1e-12) return 1
  return Math.min(Math.max(1 - (value - foot) / span, 0), 1)
}

/** Sorts what stands on the stage so the far things are painted first: by depth row, then
 *  along `second`, then along `third` */
export function paintOrder<T extends { centre: Vec3 }>(
  items: T[],
  cam: Projector,
  second: 0 | 1,
  third: 0 | 1,
): T[] {
  const key = (it: T, axis: 0 | 1 | 2) => cam.farKey(axis, it.centre[axis])
  return [...items].sort((a, b) => {
    for (const axis of [2, second, third] as const) {
      const diff = key(b, axis) - key(a, axis)
      if (Math.abs(diff) > 1e-6) return diff
    }
    return 0
  })
}

/** The convex outline of projected points, as x, y pairs */
export function hullOf(points: Array<[number, number]>): number[] {
  const pts = [...points].sort((a, b) => a[0] - b[0] || a[1] - b[1])
  if (pts.length < 3) return pts.flat()
  const turn = (o: [number, number], a: [number, number], b: [number, number]) =>
    (a[0] - o[0]) * (b[1] - o[1]) - (a[1] - o[1]) * (b[0] - o[0])
  const half = (list: Array<[number, number]>) => {
    const out: Array<[number, number]> = []
    for (const p of list) {
      while (out.length >= 2 && turn(out[out.length - 2]!, out[out.length - 1]!, p) <= 0) out.pop()
      out.push(p)
    }
    out.pop()
    return out
  }
  return [...half(pts), ...half(pts.reverse())].flat()
}

export const polyPath = (pts: Array<[number, number]>): string =>
  pts
    .map(
      (p, i) => `${i ? 'L' : 'M'} ${Math.round(p[0] * 100) / 100} ${Math.round(p[1] * 100) / 100}`,
    )
    .join(' ') + ' Z'

const RIM_STEPS = 4

/** How much colour the rim keeps where it faces the screen angle `deg` (90 is the front) */
function rimShade(deg: number): number {
  const { right, front, left } = PIE_SOLID.rim
  const side = Math.cos((deg * Math.PI) / 180)
  return side >= 0 ? front + (right - front) * side : front + (left - front) * -side
}

export interface PieSlice3D {
  /** Screen angle the slice starts at, degrees clockwise from 3 o'clock, and its sweep */
  startDeg: number
  sweepDeg: number
  /** How far the slice is pulled out, in diameters */
  explode: number
  /** An outline-only slice has a top and no sides */
  hollow?: boolean
}

export interface PieSolid3D {
  /** Side faces, far slices first: the rim and, where a gap shows them, the cut faces */
  sides: Array<{ slice: number; pts: Array<[number, number]>; shade: number }>
  /** Top faces, in slice order */
  tops: Array<{ slice: number; pts: Array<[number, number]>; label: [number, number] }>
}

/**
 * A 3-D pie as its camera sees it: a disc of thickness `PIE_SOLID.thickness` tilted by rotX,
 * with the far half foreshortened by the perspective, fitted into `room`.
 */
export function pieSolid(
  view: View3D,
  slices: PieSlice3D[],
  room: { x: number; y: number; w: number; h: number },
): PieSolid3D {
  const rad = Math.PI / 180
  const rotX = Math.min(Math.max(view.rotX, PIE_SOLID.minRotX), PIE_SOLID.maxRotX)
  const thick = PIE_SOLID.thickness * ((view.hPct ?? 100) / 100)
  const cam = stageProjector({ ...view, rotX, rotY: 0, rAngAx: false }, 2, thick, 2)
  // a screen angle on the unit disc: 12 o'clock is the far side
  const onDisc = (deg: number, r: number, y: number, off: [number, number]): Vec3 => [
    1 + Math.cos(deg * rad) * r + off[0],
    y,
    1 - Math.sin(deg * rad) * r + off[1],
  ]
  const maxExpl = slices.reduce((m, s) => Math.max(m, s.explode), 0)
  let x0 = Infinity
  let x1 = -Infinity
  let y0 = Infinity
  let y1 = -Infinity
  for (let deg = 0; deg < 360; deg += 6)
    for (const y of [0, thick]) {
      const [sx, sy] = cam.project(onDisc(deg, 1, y, [0, 0]))
      x0 = Math.min(x0, sx)
      x1 = Math.max(x1, sx)
      y0 = Math.min(y0, sy)
      y1 = Math.max(y1, sy)
    }
  const scale =
    Math.max(Math.min(room.w / (x1 - x0), (room.h * PIE_SOLID.hFill) / (y1 - y0)), 5) /
    (1 + 2 * maxExpl)
  const offX = room.x + room.w / 2 - ((x0 + x1) / 2) * scale
  const offY = room.y + room.h / 2 - ((y0 + y1) / 2) * scale
  const at = (p: Vec3): [number, number] => {
    const [sx, sy] = cam.project(p)
    return [offX + sx * scale, offY + sy * scale]
  }
  const steps = (start: number, sweep: number) => {
    const n = Math.max(1, Math.ceil(sweep / 3))
    return Array.from({ length: n + 1 }, (_, k) => start + (sweep * k) / n)
  }
  const out: PieSolid3D = { sides: [], tops: [] }
  const groups: Array<{ far: number; faces: PieSolid3D['sides'] }> = []
  slices.forEach((s, slice) => {
    if (s.sweepDeg <= 0) return
    const mid = (s.startDeg + s.sweepDeg / 2) * rad
    const off: [number, number] = [Math.cos(mid) * s.explode * 2, -Math.sin(mid) * s.explode * 2]
    const angles = steps(s.startDeg, s.sweepDeg)
    const full = s.sweepDeg >= 359.999
    const top = angles.map((a) => at(onDisc(a, 1, thick, off)))
    out.tops.push({
      slice,
      pts: full ? top.slice(0, -1) : [at(onDisc(0, 0, thick, off)), ...top],
      label: at(onDisc(s.startDeg + s.sweepDeg / 2, 0.66, thick, off)),
    })
    if (s.hollow) return
    const faces: PieSolid3D['sides'] = []
    const before = slices[(slice + slices.length - 1) % slices.length]!
    const after = slices[(slice + 1) % slices.length]!
    const cut = (deg: number) => {
      // the cut face looks away from the slice, across the radius it lies on
      const sign = deg === s.startDeg ? 1 : -1
      const n: Vec3 = [sign * Math.sin(deg * rad), 0, sign * Math.cos(deg * rad)]
      const centre = onDisc(deg, 0.5, thick / 2, off)
      if (dot(n, cam.viewAt(centre)) >= 0) return
      faces.push({
        slice,
        shade: PIE_SOLID.cutShade,
        pts: [
          at(onDisc(deg, 0, thick, off)),
          at(onDisc(deg, 1, thick, off)),
          at(onDisc(deg, 1, 0, off)),
          at(onDisc(deg, 0, 0, off)),
        ],
      })
    }
    if (!full) {
      if (s.explode > 0 || before.explode > 0 || before.hollow) cut(s.startDeg)
      if (s.explode > 0 || after.explode > 0 || after.hollow) cut(s.startDeg + s.sweepDeg)
    }
    // the rim: each run of the arc whose outside the eye sees is one face
    let run: number[] = []
    const flush = () => {
      if (run.length >= 2)
        faces.push({
          slice,
          shade: rimShade((run[0]! + run[run.length - 1]!) / 2),
          pts: [
            ...run.map((a) => at(onDisc(a, 1, thick, off))),
            ...[...run].reverse().map((a) => at(onDisc(a, 1, 0, off))),
          ],
        })
      run = []
    }
    for (let k = 0; k + 1 < angles.length; k++) {
      const a = (angles[k]! + angles[k + 1]!) / 2
      const n: Vec3 = [Math.cos(a * rad), 0, -Math.sin(a * rad)]
      if (dot(n, cam.viewAt(onDisc(a, 1, thick / 2, off))) < 0) {
        if (!run.length) run.push(angles[k]!)
        run.push(angles[k + 1]!)
        // the rim darkens from left to right: a new face every few degrees
        if (run.length > RIM_STEPS) {
          flush()
          // one step back: the next face lies over the seam
          run.push(angles[k]!, angles[k + 1]!)
        }
      } else flush()
    }
    flush()
    groups.push({
      far: cam.depth(onDisc(s.startDeg + s.sweepDeg / 2, 0.6, thick / 2, off)),
      faces,
    })
  })
  groups.sort((a, b) => b.far - a.far)
  for (const g of groups) out.sides.push(...g.faces)
  return out
}
