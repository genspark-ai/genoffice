/**
 * 3-D rotation: the scene camera turns the picture out of the page plane,
 * with the extrusion and bevel depth drawn as solid sides behind it.
 */
import type { Rgba } from '../color'
import { Img, type Mask, sampleBilinear } from './img'
import type { Scene, Spec } from './spec'

interface CamPreset {
  lat: number
  lon: number
  rev: number
  /** 0 = parallel projection */
  fov: number
}

const FOV_DEFAULT = 45
/** the eye distance times tan(fov/2) is a constant 452.9 pt */
const CAM_REACH_PT = 452.9
const DEG = Math.PI / 180

const d = (v: number) => v / 60000
const cam = (lat: number, lon: number, rev: number, fov = 0): CamPreset => ({
  lat: d(lat),
  lon: d(lon),
  rev: d(rev),
  fov,
})

/** view rotation of the preset cameras; oblique and legacy cameras count as a front view */
const CAM_PRESETS: Record<string, CamPreset> = {
  orthographicFront: cam(0, 0, 0),
  isometricBottomDown: cam(2124000, 18882000, 17988000),
  isometricBottomUp: cam(2124000, 2718000, 3612000),
  isometricLeftDown: cam(2100000, 2700000, 0),
  isometricLeftUp: cam(19500000, 2700000, 0),
  isometricOffAxis1Left: cam(1080000, 3840000, 0),
  isometricOffAxis1Right: cam(1080000, 20040000, 0),
  isometricOffAxis1Top: cam(18078000, 18390000, 3456000),
  isometricOffAxis2Left: cam(1080000, 1560000, 0),
  isometricOffAxis2Right: cam(1080000, 17760000, 0),
  isometricOffAxis2Top: cam(18078000, 3210000, 18144000),
  isometricOffAxis3Bottom: cam(3522000, 18390000, 18144000),
  isometricOffAxis3Left: cam(20520000, 3840000, 0),
  isometricOffAxis3Right: cam(20520000, 20040000, 0),
  isometricOffAxis4Bottom: cam(3522000, 3210000, 3456000),
  isometricOffAxis4Left: cam(20520000, 1560000, 0),
  isometricOffAxis4Right: cam(20520000, 17760000, 0),
  isometricRightDown: cam(19500000, 18900000, 0),
  isometricRightUp: cam(2100000, 18900000, 0),
  isometricTopDown: cam(19476000, 2718000, 17988000),
  isometricTopUp: cam(19476000, 18882000, 3612000),
  perspectiveAbove: cam(20400000, 0, 0, FOV_DEFAULT),
  perspectiveAboveLeftFacing: cam(2358000, 858000, 20466000, FOV_DEFAULT),
  perspectiveAboveRightFacing: cam(2358000, 20742000, 1134000, FOV_DEFAULT),
  perspectiveBelow: cam(1200000, 0, 0, FOV_DEFAULT),
  perspectiveContrastingLeftFacing: cam(624000, 2634000, 21384000, FOV_DEFAULT),
  perspectiveContrastingRightFacing: cam(624000, 18966000, 216000, FOV_DEFAULT),
  perspectiveFront: cam(0, 0, 0, FOV_DEFAULT),
  perspectiveHeroicExtremeLeftFacing: cam(486000, 2070000, 21426000, 80),
  perspectiveHeroicExtremeRightFacing: cam(486000, 19530000, 174000, 80),
  perspectiveHeroicLeftFacing: cam(20940000, 858000, 156000, FOV_DEFAULT),
  perspectiveHeroicRightFacing: cam(20940000, 20742000, 21444000, FOV_DEFAULT),
  perspectiveLeft: cam(0, 1200000, 0, FOV_DEFAULT),
  perspectiveRelaxed: cam(18576000, 0, 0, FOV_DEFAULT),
  perspectiveRelaxedModerately: cam(19488000, 0, 0, FOV_DEFAULT),
  perspectiveRight: cam(0, 20400000, 0, FOV_DEFAULT),
}

/** the camera rotation (degrees) and field of view (0 = parallel) */
export function sceneView(sc: Scene): CamPreset {
  const p = CAM_PRESETS[sc.camera] ?? CAM_PRESETS.orthographicFront!
  const v = { ...p }
  if (sc.hasCamRot) {
    v.lat = d(sc.camLat)
    v.lon = d(sc.camLon)
    v.rev = d(sc.camRev)
  }
  if (sc.fov > 0 && v.fov > 0) v.fov = d(sc.fov)
  return v
}

const nonZeroAngle = (a: number): boolean => {
  a %= 360
  if (a < 0) a += 360
  return a > 0.01 && a < 359.99
}

/** whether the camera turns the picture out of the page plane */
export function has3D(s: Spec): boolean {
  const v = sceneView(s.scene)
  return nonZeroAngle(v.lat) || nonZeroAngle(v.lon)
}

type Mat3 = number[][]

const mul = (a: Mat3, b: Mat3): Mat3 =>
  [0, 1, 2].map((i) =>
    [0, 1, 2].map((j) => a[i]![0]! * b[0]![j]! + a[i]![1]! * b[1]![j]! + a[i]![2]! * b[2]![j]!),
  )

const rotX = (deg: number): Mat3 => {
  const c = Math.cos(deg * DEG)
  const s = Math.sin(deg * DEG)
  return [
    [1, 0, 0],
    [0, c, -s],
    [0, s, c],
  ]
}
const rotY = (deg: number): Mat3 => {
  const c = Math.cos(deg * DEG)
  const s = Math.sin(deg * DEG)
  return [
    [c, 0, s],
    [0, 1, 0],
    [-s, 0, c],
  ]
}
const rotZ = (deg: number): Mat3 => {
  const c = Math.cos(deg * DEG)
  const s = Math.sin(deg * DEG)
  return [
    [c, -s, 0],
    [s, c, 0],
    [0, 0, 1],
  ]
}

function inv3(a: Mat3): Mat3 | null {
  const [[a00, a01, a02], [a10, a11, a12], [a20, a21, a22]] = a as [
    [number, number, number],
    [number, number, number],
    [number, number, number],
  ]
  const det =
    a00 * (a11 * a22 - a12 * a21) - a01 * (a10 * a22 - a12 * a20) + a02 * (a10 * a21 - a11 * a20)
  if (Math.abs(det) < 1e-12) return null
  return [
    [(a11 * a22 - a12 * a21) / det, (a02 * a21 - a01 * a22) / det, (a01 * a12 - a02 * a11) / det],
    [(a12 * a20 - a10 * a22) / det, (a00 * a22 - a02 * a20) / det, (a02 * a10 - a00 * a12) / det],
    [(a10 * a21 - a11 * a20) / det, (a01 * a20 - a00 * a21) / det, (a00 * a11 - a01 * a10) / det],
  ]
}

/**
 * Maps the picture's local plane (px from its centre, y down, z towards the
 * viewer) onto the page around the shape centre.
 */
export class Projector {
  /** shape rotation after the camera rotation */
  readonly m: Mat3
  /** eye distance in px, Infinity for parallel cameras */
  readonly d: number

  constructor(s: Spec, k: number) {
    const v = sceneView(s.scene)
    this.m = mul(mul(mul(rotZ(s.rot), rotZ(-v.rev)), rotX(-v.lat)), rotY(-v.lon))
    this.d = Infinity
    if (v.fov > 0) {
      const f = Math.min(Math.max(v.fov, 0.5), 179.5)
      this.d = (CAM_REACH_PT * 12700 * k) / Math.tan((f / 2) * DEG)
    }
  }

  point(u: number, v: number, z: number): [number, number] {
    const m = this.m
    const x = m[0]![0]! * u + m[0]![1]! * v + m[0]![2]! * z
    const y = m[1]![0]! * u + m[1]![1]! * v + m[1]![2]! * z
    if (!Number.isFinite(this.d)) return [x, y]
    const w = m[2]![0]! * u + m[2]![1]! * v + m[2]![2]! * z
    const f = this.d / Math.max(this.d - w, 1e-3)
    return [x * f, y * f]
  }

  /** homography of the plane at depth z: page = H (u, v, 1) */
  plane(z: number): Mat3 {
    const m = this.m
    const h: Mat3 = [
      [m[0]![0]!, m[0]![1]!, m[0]![2]! * z],
      [m[1]![0]!, m[1]![1]!, m[1]![2]! * z],
      [0, 0, 1],
    ]
    if (Number.isFinite(this.d))
      h[2] = [-m[2]![0]! / this.d, -m[2]![1]! / this.d, 1 - (m[2]![2]! * z) / this.d]
    return h
  }

  /** the front of the picture looks towards the viewer */
  facing(): boolean {
    return this.m[2]![2]! >= 0
  }
}

/** draws src (shape centre at lcx, lcy) lying at depth z over dst (centre ocx, ocy) */
function warpPlane(
  dst: Img,
  src: Img,
  p: Projector,
  z: number,
  lcx: number,
  lcy: number,
  ocx: number,
  ocy: number,
  tint?: (px: Float32Array) => void,
): void {
  const inv = inv3(p.plane(z))
  if (!inv) return
  const [i0, i1, i2] = inv as [number[], number[], number[]]
  const px = new Float32Array(4)
  const D = dst.pix
  for (let y = 0; y < dst.h; y++) {
    for (let x = 0; x < dst.w; x++) {
      const X = x + 0.5 - ocx
      const Y = y + 0.5 - ocy
      const w = i2[0]! * X + i2[1]! * Y + i2[2]!
      if (w <= 1e-9) continue
      const sx = (i0[0]! * X + i0[1]! * Y + i0[2]!) / w + lcx - 0.5
      const sy = (i1[0]! * X + i1[1]! * Y + i1[2]!) / w + lcy - 0.5
      if (sx < -1 || sy < -1 || sx > src.w || sy > src.h) continue
      sampleBilinear(src, sx, sy, px)
      if (px[3]! <= 0) continue
      // the coverage hides what is under, even where the surface is translucent
      const kk = 1 - px[3]!
      tint?.(px)
      const o = (y * dst.w + x) * 4
      D[o] = px[0]! + D[o]! * kk
      D[o + 1] = px[1]! + D[o + 1]! * kk
      D[o + 2] = px[2]! + D[o + 2]! * kk
      D[o + 3] = px[3]! + D[o + 3]! * kk
    }
  }
}

/** visible thickness (EMU): extrusion plus bevels */
const depth3D = (s: Spec): number => s.extrusionH + (s.bevelT?.h ?? 0) + (s.bevelB?.h ?? 0)

/** front face opacity and brightness, side opacity; "clear" is tinted glass */
const materialLook = (s: Spec): [number, number, number] =>
  s.material === 'clear' ? [0.76, 0.72, 0.7] : [1, 1, 1]

function sideColor(s: Spec, local: Img): Rgba {
  if (s.extrusionColor.a > 0) return s.extrusionColor
  if (s.line && s.line.color.a > 0) return s.line.color
  let r = 0
  let g = 0
  let b = 0
  let a = 0
  for (let i = 0; i < local.pix.length; i += 4) {
    r += local.pix[i]!
    g += local.pix[i + 1]!
    b += local.pix[i + 2]!
    a += local.pix[i + 3]!
  }
  return a <= 0 ? { r: 0.8, g: 0.8, b: 0.8, a: 1 } : { r: r / a, g: g / a, b: b / a, a: 1 }
}

/**
 * Stores in the red channel of the silhouette how much light the side wall
 * gets at each point of the outline (outward normal turned by the camera,
 * against a light coming mostly from the viewer).
 */
function litSides(sil: Img, p: Projector): void {
  const { w, h } = sil
  const a = new Float32Array(w * h)
  for (let i = 0; i < a.length; i++) a[i] = sil.pix[i * 4 + 3]!
  const b = new Float32Array(w * h)
  const r = 2
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      let sum = 0
      let n = 0
      for (let j = -r; j <= r; j++) {
        const yy = y + j
        if (yy < 0 || yy >= h) continue
        for (let i = -r; i <= r; i++) {
          const xx = x + i
          if (xx < 0 || xx >= w) continue
          sum += a[yy * w + xx]!
          n++
        }
      }
      b[y * w + x] = sum / n
    }
  }
  const ln = Math.hypot(0.3, 0.3, 0.9)
  const [lx, ly, lz] = [0.3 / ln, 0.3 / ln, 0.9 / ln]
  const m = p.m
  const at = (x: number, y: number) => (x < 0 || y < 0 || x >= w || y >= h ? 0 : b[y * w + x]!)
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const gx = at(x + 1, y) - at(x - 1, y)
      const gy = at(x, y + 1) - at(x, y - 1)
      const g = Math.hypot(gx, gy)
      let light = 0.8
      if (g > 1e-4) {
        const nx = -gx / g
        const ny = -gy / g
        const sx = m[0]![0]! * nx + m[0]![1]! * ny
        const sy = m[1]![0]! * nx + m[1]![1]! * ny
        const sz = m[2]![0]! * nx + m[2]![1]! * ny
        light = Math.max(0.25, 0.5 + 0.45 * (sx * lx + sy * ly + sz * lz))
      }
      const i = (y * w + x) * 4
      sil.pix[i] = light * sil.pix[i + 3]!
    }
  }
}

/**
 * Projects the local canvas (already outlined and bevelled) through the scene
 * camera, drawing the extruded sides behind the front face. Returns the page
 * image, the shape centre on it and the face coverage (what hides the shadow).
 */
export function toPage3D(
  local: Img,
  s: Spec,
  W: number,
  H: number,
  pad: number,
  extra: number,
  k: number,
): { page: Img; cx: number; cy: number; hole: Mask } {
  const p = new Projector(s, k)
  const lcx = pad + W / 2
  const lcy = pad + H / 2
  const depth = depth3D(s) * k
  const [faceA, faceC, sideA] = materialLook(s)
  let x0 = Infinity
  let y0 = Infinity
  let x1 = -Infinity
  let y1 = -Infinity
  for (const z of [0, -depth]) {
    for (const [cu, cv] of [
      [-lcx, -lcy],
      [lcx, -lcy],
      [lcx, lcy],
      [-lcx, lcy],
    ] as const) {
      const [x, y] = p.point(cu, cv, z)
      x0 = Math.min(x0, x)
      y0 = Math.min(y0, y)
      x1 = Math.max(x1, x)
      y1 = Math.max(y1, y)
    }
  }
  const ow = Math.ceil(x1 - x0 + 2 * extra) + 2
  const oh = Math.ceil(y1 - y0 + 2 * extra) + 2
  const ocx = -x0 + extra + 1
  const ocy = -y0 + extra + 1
  const out = new Img(ow, oh)

  // geometric silhouette: the picture's own transparency does not thin the solid
  const sil = new Img(local.w, local.h)
  let amax = 0
  for (let i = 3; i < local.pix.length; i += 4) amax = Math.max(amax, local.pix[i]!)
  if (amax <= 0) amax = 1
  for (let i = 0; i < local.pix.length; i += 4) {
    const a = Math.min(1, local.pix[i + 3]! / amax)
    sil.pix[i] = sil.pix[i + 1] = sil.pix[i + 2] = sil.pix[i + 3] = a
  }
  if (depth >= 0.5) {
    const c = sideColor(s, local)
    litSides(sil, p)
    const [ax, ay] = p.point(0, 0, 0)
    const [bx, by] = p.point(0, 0, -depth)
    const n = Math.min(160, Math.max(2, Math.ceil(Math.hypot(bx - ax, by - ay) * 1.5)))
    const front = p.facing()
    for (let i = 0; i <= n; i++) {
      const t = i / n // 0 = far layer, 1 = near layer
      const z = front ? -depth * (1 - t) : -depth * t
      // lit towards the back edge, dark in the groove under the front bevel
      const shade = t > 0.7 ? 0.7 : 1 - (0.08 * t) / 0.7
      const r = c.r * shade
      const g = c.g * shade
      const b = c.b * shade
      warpPlane(out, sil, p, z, lcx, lcy, ocx, ocy, (px) => {
        const l = px[0]! / px[3]!
        const a = px[3]! * sideA
        px[0] = r * l * a
        px[1] = g * l * a
        px[2] = b * l * a
        px[3] = a
      })
    }
  }
  const tint =
    faceA < 1 || faceC < 1
      ? (px: Float32Array) => {
          px[0]! *= faceA * faceC
          px[1]! *= faceA * faceC
          px[2]! *= faceA * faceC
          px[3]! *= faceA
        }
      : undefined
  const zf = p.facing() ? 0 : -depth
  // the face hides whatever lies behind it, even when it is see-through
  warpPlane(out, sil, p, zf, lcx, lcy, ocx, ocy, (px) => px.fill(0))
  const face = new Img(ow, oh)
  warpPlane(face, sil, p, zf, lcx, lcy, ocx, ocy)
  warpPlane(out, local, p, zf, lcx, lcy, ocx, ocy, tint)
  return { page: out, cx: ocx, cy: ocy, hole: face.alpha() }
}
