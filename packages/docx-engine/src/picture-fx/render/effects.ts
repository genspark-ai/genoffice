/**
 * Picture colour effects, corrections, outline, soft edges, glow, shadows,
 * reflection and bevel shading.
 */
import { artistic } from './artistic'
import {
  blurImg,
  blurMask,
  clamp,
  clamp01,
  distanceTo,
  Img,
  Mask,
  sampleBilinear,
  sampleMask,
  signedDistance,
} from './img'
import { rasterize, type Path, type Pt } from './raster'
import { removeBackground } from './background'
import { DASH_PATTERNS } from '../presets'
import type { BlipFx, Reflection, Shadow, Spec } from './spec'

/** rendering tunables */
export const TUNE = {
  /** gaussian sigma = blurRad × shadowSigma */
  shadowSigma: 0.36,
  /** glow sigma = rad × glowSigma, after a dilation of glowGrow × rad */
  glowSigma: 0.35,
  glowGrow: 0,
  /** soft edge: smoothstep over [shift × rad, rad] of inside distance */
  softEdgeShift: 0.65,
  reflSigma: 0.5,
  bevelLight: 0.9,
  bevelDark: 0.2,
  bevelAzimuth: 0,
  bevelElev: 50,
  bevelRevGain: 1,
}

const DEG = Math.PI / 180

type PxFn = (r: number, g: number, b: number, a: number) => [number, number, number, number]

function each(im: Img, f: PxFn): void {
  const p = im.pix
  for (let i = 0; i < p.length; i += 4) {
    const a = p[i + 3]!
    if (a <= 0) continue
    const [r, g, b, a2] = f(p[i]! / a, p[i + 1]! / a, p[i + 2]! / a, a)
    p[i] = clamp01(r) * a2
    p[i + 1] = clamp01(g) * a2
    p[i + 2] = clamp01(b) * a2
    p[i + 3] = a2
  }
}

/** colour-only per-pixel map in straight colour, alpha kept */
export function eachPx(
  im: Img,
  f: (r: number, g: number, b: number) => [number, number, number],
): void {
  const p = im.pix
  for (let i = 0; i < p.length; i += 4) {
    const a = p[i + 3]!
    if (a <= 0) continue
    const [r, g, b] = f(p[i]! / a, p[i + 1]! / a, p[i + 2]! / a)
    p[i] = clamp01(r) * a
    p[i + 1] = clamp01(g) * a
    p[i + 2] = clamp01(b) * a
  }
}

export function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const mx = Math.max(r, g, b)
  const mn = Math.min(r, g, b)
  const l = (mx + mn) / 2
  if (mx === mn) return [0, 0, l]
  const d = mx - mn
  const s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn)
  let h: number
  if (mx === r) h = (g - b) / d + (g < b ? 6 : 0)
  else if (mx === g) h = (b - r) / d + 2
  else h = (r - g) / d + 4
  return [h * 60, s, l]
}

export function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) return [l, l, l]
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s
  const p = 2 * l - q
  let hk = (h % 360) / 360
  if (hk < 0) hk++
  const f = (t: number) => {
    if (t < 0) t++
    if (t > 1) t--
    if (t < 1 / 6) return p + (q - p) * 6 * t
    if (t < 0.5) return q
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6
    return p
  }
  return [f(hk + 1 / 3), f(hk), f(hk - 1 / 3)]
}

/** one colour transform of the picture (a:blip child or a14 effect) */
export function applyBlipFx(im: Img, e: BlipFx): void {
  const n = (k: string, def: number) => e.num[k] ?? def
  switch (e.kind) {
    case 'alphaModFix': {
      const amt = n('amt', 100000) / 100000
      each(im, (r, g, b, a) => [r, g, b, clamp01(a * amt)])
      break
    }
    case 'duotone': {
      const [c1, c2] = e.colors
      if (!c1 || !c2) return
      each(im, (r, g, b, a) => {
        const t = 0.2126 * r + 0.7152 * g + 0.0722 * b
        return [c1.r + (c2.r - c1.r) * t, c1.g + (c2.g - c1.g) * t, c1.b + (c2.b - c1.b) * t, a]
      })
      break
    }
    case 'grayscl':
      each(im, (r, g, b, a) => {
        const t = 0.299 * r + 0.587 * g + 0.114 * b
        return [t, t, t, a]
      })
      break
    case 'biLevel': {
      const th = n('thresh', 50000) / 100000
      each(im, (r, g, b, a) => {
        const v = 0.299 * r + 0.587 * g + 0.114 * b >= th ? 1 : 0
        return [v, v, v, a]
      })
      break
    }
    case 'lum': {
      const br = n('bright', 0) / 100000
      const ct = n('contrast', 0) / 100000
      const slope = ct >= 0 ? 1 / Math.max(1 - ct, 0.001) : 1 + ct
      const f = (v: number) => (v - 0.5) * slope + 0.5 + br
      each(im, (r, g, b, a) => [f(r), f(g), f(b), a])
      break
    }
    case 'clrChange': {
      const [from, to] = e.colors
      if (!from || !to) return
      const useA = (e.num.useA ?? 1) !== 0
      // "Set Transparent Color" matches with a small tolerance
      const tol = 3 / 255
      each(im, (r, g, b, a) => {
        if (
          Math.abs(r - from.r) <= tol &&
          Math.abs(g - from.g) <= tol &&
          Math.abs(b - from.b) <= tol
        )
          return [to.r, to.g, to.b, useA || to.a < 1 ? a * to.a : a]
        return [r, g, b, a]
      })
      break
    }
    case 'clrRepl': {
      const [c] = e.colors
      if (!c) return
      each(im, (_r, _g, _b, a) => [c.r, c.g, c.b, a])
      break
    }
    case 'alphaBiLevel': {
      const th = n('thresh', 50000) / 100000
      each(im, (r, g, b, a) => [r, g, b, a >= th ? 1 : 0])
      break
    }
    case 'alphaCeiling':
      each(im, (r, g, b, a) => [r, g, b, a > 0 ? 1 : a])
      break
    case 'alphaFloor':
      each(im, (r, g, b, a) => [r, g, b, a < 1 ? 0 : a])
      break
    case 'alphaInv':
      each(im, (r, g, b, a) => [r, g, b, 1 - a])
      break
    case 'alphaRepl': {
      const v = n('a', 100000) / 100000
      each(im, (r, g, b) => [r, g, b, v])
      break
    }
    case 'hsl': {
      const dh = n('hue', 0) / 60000
      const ds = n('sat', 0) / 100000
      const dl = n('lum', 0) / 100000
      each(im, (r, g, b, a) => {
        const [h, s, l] = rgbToHsl(r, g, b)
        return [...hslToRgb(h + dh, clamp01(s + ds), clamp01(l + dl)), a]
      })
      break
    }
    case 'tint': {
      const hue = n('hue', 0) / 60000
      const amt = Math.abs(n('amt', 0) / 100000)
      each(im, (r, g, b, a) => {
        const [, s, l] = rgbToHsl(r, g, b)
        return [...hslToRgb(hue, s * (1 - amt), l), a]
      })
      break
    }
    default:
      applyImgEffect(im, e.kind, e.num)
  }
}

/** a picture effect (a14:imgEffect child) */
export function applyImgEffect(im: Img, kind: string, num: Record<string, number>): void {
  const n = (k: string, def: number) => num[k] ?? def
  switch (kind) {
    case 'brightnessContrast':
      brightnessContrast(im, n('bright', 0) / 100000, n('contrast', 0) / 100000)
      break
    case 'saturation':
      saturation(im, n('sat', 100000) / 100000)
      break
    case 'colorTemperature':
      colorTemperature(im, n('colorTemp', 6500))
      break
    case 'sharpenSoften':
      sharpenSoften(im, n('amount', 0) / 100000)
      break
    case 'backgroundRemoval':
      removeBackground(im, num)
      break
    default:
      artistic(im, kind, num)
  }
}

/**
 * Corrections (both -1..1): brightness scales the values, positive
 * contrast is a tanh s-curve and negative contrast its inverse.
 */
export function brightnessContrast(im: Img, br: number, ct: number): void {
  const lut = new Float32Array(1024)
  for (let i = 0; i < 1024; i++) {
    let x = i / 1023
    x = br >= 0 ? x * (1 + 1.46 * br) : x * (1 + br)
    const t = 2 * x - 1
    if (ct > 0) {
      const k = 4 * ct
      x = 0.5 + (0.5 * Math.tanh(k * t)) / Math.tanh(k)
    } else if (ct < 0) {
      const k = 4.82 * -ct
      const a = 1 + 0.306 * -ct
      const v = clamp(t * Math.tanh(k), -0.999999, 0.999999)
      x = 0.5 + (0.5 * a * Math.atanh(v)) / k
    }
    lut[i] = clamp01(x)
  }
  const f = (v: number) => lut[Math.round(clamp01(v) * 1023)]!
  eachPx(im, (r, g, b) => [f(r), f(g), f(b)])
}

/** HSL saturation: multiplied below 100 %, raised to 1/s above */
export function saturation(im: Img, s: number): void {
  eachPx(im, (r, g, b) => {
    const mx = Math.max(r, g, b)
    const mn = Math.min(r, g, b)
    const d = mx - mn
    if (d <= 0) return [r, g, b]
    const l = (mx + mn) / 2
    const S = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn)
    const S2 = s > 1 ? Math.pow(S, 1 / s) : S * s
    const k = (S2 * (1 - Math.abs(2 * l - 1))) / d
    return [l + (r - l) * k, l + (g - l) * k, l + (b - l) * k]
  })
}

/** per-channel affine maps, interpolated in mireds */
const TEMP_TABLE: { mired: number; ab: [number, number][] }[] = [
  {
    mired: 1e6 / 11200,
    ab: [
      [1.0749, 5.68 / 255],
      [0.9944, -0.55 / 255],
      [0.8941, -9.33 / 255],
    ],
  },
  {
    mired: 1e6 / 8800,
    ab: [
      [1.0497, 3.15 / 255],
      [0.9997, -0.89 / 255],
      [0.932, -5.83 / 255],
    ],
  },
  {
    mired: 1e6 / 7200,
    ab: [
      [1.0224, 0.58 / 255],
      [0.9948, 0.38 / 255],
      [0.9746, -2.53 / 255],
    ],
  },
  {
    mired: 1e6 / 6500,
    ab: [
      [1, 0],
      [1, 0],
      [1, 0],
    ],
  },
  {
    mired: 1e6 / 4700,
    ab: [
      [0.9326, -3.06 / 255],
      [1.0126, 0.5 / 255],
      [1.1399, 6.16 / 255],
    ],
  },
]

function tempCoef(kelvin: number): [number, number][] {
  const m = 1e6 / clamp(kelvin, 1500, 11500)
  const t = TEMP_TABLE
  let i = 0
  while (i < t.length - 2 && m > t[i + 1]!.mired) i++
  const a = t[i]!
  const b = t[i + 1]!
  const f = (m - a.mired) / (b.mired - a.mired)
  return a.ab.map(([a0, a1], c) => [a0 + (b.ab[c]![0] - a0) * f, a1 + (b.ab[c]![1] - a1) * f])
}

/** Color Tone (6500 K neutral) */
export function colorTemperature(im: Img, kelvin: number): void {
  if (Math.abs(kelvin - 6500) < 1) return
  const [cr, cg, cb] = tempCoef(kelvin) as [[number, number], [number, number], [number, number]]
  eachPx(im, (r, g, b) => [r * cr[0] + cr[1], g * cg[0] + cg[1], b * cb[0] + cb[1]])
}

/** amount > 0 sharpens (unsharp mask), < 0 softens */
export function sharpenSoften(im: Img, amount: number): void {
  if (!amount) return
  const sigma = Math.max(1, (im.w + im.h) / 800)
  const bl = blurImg(im, sigma * Math.max(1, Math.abs(amount) * 2))
  const p = im.pix
  if (amount < 0) {
    const f = -amount
    for (let i = 0; i < p.length; i++) p[i]! += (bl.pix[i]! - p[i]!) * f
    return
  }
  const f = amount * 1.5
  for (let i = 0; i < p.length; i += 4) {
    const a = p[i + 3]!
    for (let c = 0; c < 3; c++) {
      const v = p[i + c]! + (p[i + c]! - bl.pix[i + c]!) * f
      p[i + c] = v < 0 ? 0 : v > a ? a : v
    }
  }
}

// ---------- outline ----------

export const rectPts = (x: number, y: number, w: number, h: number): Pt[] => [
  { x, y },
  { x: x + w, y },
  { x: x + w, y: y + h },
  { x, y: y + h },
]

export function strokeMask(
  s: Spec,
  cov: Mask,
  pad: number,
  W: number,
  H: number,
  lineW: number,
  lw: number,
  lh: number,
  outline?: Path,
): Mask {
  const band = solidStroke(s, cov, pad, W, H, lineW, lw, lh)
  const parts = COMPOUND_LINES[s.line!.cmpd]
  if (parts) applyCompound(band, cov, parts, lineW, s.line!.align === 'in' ? 0 : lineW / 2)
  const pattern = DASH_PATTERNS[s.line!.dash]
  if (pattern && outline) applyDashes(band, outline, pattern, lineW)
  return band
}

/** a:ln cmpd: the bands of the line across its width, from the outside in (fractions) */
const COMPOUND_LINES: Record<string, readonly number[]> = {
  dbl: [1 / 3, 1 / 3, 1 / 3],
  thickThin: [0.6, 0.2, 0.2],
  thinThick: [0.2, 0.2, 0.6],
  tri: [1 / 6, 1 / 6, 1 / 3, 1 / 6, 1 / 6],
}

/** keeps the bands of a compound line: `parts` alternate line and gap across the width */
function applyCompound(
  band: Mask,
  cov: Mask,
  parts: readonly number[],
  lineW: number,
  outer: number,
): void {
  const sd = signedDistance(cov)
  for (let i = 0; i < band.v.length; i++) {
    if (band.v[i]! <= 0) continue
    // 0 at the outer edge of the line, 1 at its inner edge
    let t = (sd[i]! + outer) / lineW
    let on = true
    for (const p of parts) {
      if (t < p) break
      t -= p
      on = !on
    }
    if (!on) band.v[i] = 0
  }
}

/** keeps the dashes of the pattern along the outline (arc length from its first point) */
function applyDashes(band: Mask, outline: Path, pattern: readonly number[], lineW: number): void {
  const unit = Math.max(1, lineW)
  const period = pattern.reduce((a, b) => a + b, 0) * unit
  const segs: { ax: number; ay: number; dx: number; dy: number; len: number; at: number }[] = []
  for (const poly of outline) {
    let at = 0
    for (let i = 0; i < poly.length; i++) {
      const a = poly[i]!
      const b = poly[(i + 1) % poly.length]!
      const len = Math.hypot(b.x - a.x, b.y - a.y)
      if (len > 0) segs.push({ ax: a.x, ay: a.y, dx: b.x - a.x, dy: b.y - a.y, len, at })
      at += len
    }
  }
  for (let y = 0; y < band.h; y++) {
    for (let x = 0; x < band.w; x++) {
      const i = y * band.w + x
      if (band.v[i]! <= 0) continue
      const px = x + 0.5
      const py = y + 0.5
      let best = Infinity
      let s = 0
      for (const g of segs) {
        const t = clamp01(((px - g.ax) * g.dx + (py - g.ay) * g.dy) / (g.len * g.len))
        const d = (px - g.ax - t * g.dx) ** 2 + (py - g.ay - t * g.dy) ** 2
        if (d < best) {
          best = d
          s = g.at + t * g.len
        }
      }
      let pos = s % period
      let on = true
      for (const p of pattern) {
        if (pos < p * unit) break
        pos -= p * unit
        on = !on
      }
      if (!on) band.v[i] = 0
    }
  }
}

function solidStroke(
  s: Spec,
  cov: Mask,
  pad: number,
  W: number,
  H: number,
  lineW: number,
  lw: number,
  lh: number,
): Mask {
  const line = s.line!
  // stroke edges relative to the geometry edge (positive = outward)
  const [outer, inner] = line.align === 'in' ? [0, -lineW] : [lineW / 2, -lineW / 2]
  if ((s.geom === 'rect' || !s.geom) && line.join !== 'round' && line.cap !== 'rnd') {
    const o = rasterize([rectPts(pad - outer, pad - outer, W + 2 * outer, H + 2 * outer)], lw, lh)
    if (W + 2 * inner > 0 && H + 2 * inner > 0) {
      const inM = rasterize(
        [rectPts(pad - inner, pad - inner, W + 2 * inner, H + 2 * inner)],
        lw,
        lh,
      )
      for (let i = 0; i < o.v.length; i++) o.v[i] = clamp01(o.v[i]! - inM.v[i]!)
    }
    return o
  }
  return roundStroke(cov, outer, inner)
}

function roundStroke(cov: Mask, outer: number, inner: number): Mask {
  const sd = signedDistance(cov)
  const m = new Mask(cov.w, cov.h)
  for (let i = 0; i < sd.length; i++) {
    const d = sd[i]!
    m.v[i] = Math.min(clamp01(d + outer + 0.5), clamp01(-inner - d + 0.5))
  }
  return m
}

// ---------- soft edges ----------

export function applySoftEdge(im: Img, rad: number): void {
  const sd = signedDistance(im.alpha())
  const m = new Mask(im.w, im.h)
  const shift = TUNE.softEdgeShift
  for (let i = 0; i < sd.length; i++) {
    const t = clamp01((sd[i]! - shift * rad) / (rad * (1 - shift)))
    m.v[i] = t * t * (3 - 2 * t)
  }
  im.mulMask(m)
}

// ---------- glow ----------

export function glowMask(alpha: Mask, rad: number): Mask {
  const dist = distanceTo(alpha.w, alpha.h, (i) => alpha.v[i]! >= 0.5)
  const grow = TUNE.glowGrow * rad
  const m = new Mask(alpha.w, alpha.h)
  for (let i = 0; i < dist.length; i++) m.v[i] = clamp01(grow - dist[i]! + 0.5)
  return blurMask(m, TUNE.glowSigma * rad)
}

// ---------- shadows ----------

export function maskBounds(m: Mask): [number, number, number, number] {
  let x0 = m.w
  let y0 = m.h
  let x1 = 0
  let y1 = 0
  for (let y = 0; y < m.h; y++) {
    for (let x = 0; x < m.w; x++) {
      if (m.v[y * m.w + x]! > 0.02) {
        if (x < x0) x0 = x
        if (x + 1 > x1) x1 = x + 1
        if (y < y0) y0 = y
        if (y + 1 > y1) y1 = y + 1
      }
    }
  }
  return x1 <= x0 ? [0, 0, m.w, m.h] : [x0, y0, x1, y1]
}

function anchorPoint(
  algn: string,
  x0: number,
  y0: number,
  x1: number,
  y1: number,
): [number, number] {
  let ax = (x0 + x1) / 2
  let ay = (y0 + y1) / 2
  if (algn === 'tl' || algn === 'l' || algn === 'bl') ax = x0
  if (algn === 'tr' || algn === 'r' || algn === 'br') ax = x1
  if (algn === 'tl' || algn === 't' || algn === 'tr') ay = y0
  if (algn === 'bl' || algn === 'b' || algn === 'br' || algn === '') ay = y1
  return [ax, ay]
}

export function shadowMask(alpha: Mask, sh: Shadow, s: Spec, k: number): Mask {
  const sx = sh.sx === 0 ? 1 : sh.sx / 100000
  const sy = sh.sy === 0 ? 1 : sh.sy / 100000
  const kx = Math.tan((sh.kx / 60000) * DEG)
  const ky = Math.tan((sh.ky / 60000) * DEG)
  let dir = (sh.dir / 60000) * DEG
  if (sh.rotWithShape) dir += s.rot * DEG
  const ox = sh.dist * k * Math.cos(dir)
  const oy = sh.dist * k * Math.sin(dir)
  const [x0, y0, x1, y1] = maskBounds(alpha)
  const [ax, ay] = anchorPoint(sh.algn, x0, y0, x1, y1)
  // p' = A (p - a) + a + o
  const a11 = sx
  const a12 = kx * sy
  const a21 = ky * sx
  const a22 = sy
  const det = a11 * a22 - a12 * a21
  const m = new Mask(alpha.w, alpha.h)
  if (Math.abs(det) < 1e-9) return m
  const i11 = a22 / det
  const i12 = -a12 / det
  const i21 = -a21 / det
  const i22 = a11 / det
  for (let y = 0; y < alpha.h; y++) {
    for (let x = 0; x < alpha.w; x++) {
      const px = x + 0.5 - ax - ox
      const py = y + 0.5 - ay - oy
      const qx = i11 * px + i12 * py + ax
      const qy = i21 * px + i22 * py + ay
      m.v[y * alpha.w + x] = sampleMask(alpha, qx - 0.5, qy - 0.5)
    }
  }
  return blurMask(m, sh.blur * k * TUNE.shadowSigma)
}

export function innerShadow(alpha: Mask, sh: Shadow, k: number): Mask {
  const dir = (sh.dir / 60000) * DEG
  const ox = sh.dist * k * Math.cos(dir)
  const oy = sh.dist * k * Math.sin(dir)
  const inv = new Mask(alpha.w, alpha.h)
  for (let y = 0; y < alpha.h; y++)
    for (let x = 0; x < alpha.w; x++) inv.v[y * alpha.w + x] = 1 - sampleMask(alpha, x - ox, y - oy)
  const b = blurMask(inv, sh.blur * k * TUNE.shadowSigma)
  for (let i = 0; i < b.v.length; i++) b.v[i]! *= alpha.v[i]!
  return b
}

// ---------- reflection ----------

export function reflection(page: Img, r: Reflection, k: number): Img {
  const [, y0, , y1] = maskBounds(page.alpha())
  const sy = r.sy === 0 ? -1 : r.sy / 100000
  const dist = r.dist * k
  const out = new Img(page.w, page.h)
  const hgt = y1 - y0
  const stA = r.stA / 100000
  const endA = r.endA / 100000
  const stPos = r.stPos / 100000
  let endPos = r.endPos / 100000
  if (endPos <= stPos) endPos = stPos + 1e-3
  const px = new Float32Array(4)
  for (let y = 0; y < page.h; y++) {
    const dy = y + 0.5 - (y1 + dist)
    if (dy < 0) continue
    const srcY = sy > 0 ? y0 + dy / sy - 0.5 : y1 - dy / Math.abs(sy) - 0.5
    const pos = dy / (hgt * Math.abs(sy))
    const fade =
      pos <= stPos
        ? stA
        : pos >= endPos
          ? endA
          : stA + ((endA - stA) * (pos - stPos)) / (endPos - stPos)
    if (fade <= 0) continue
    for (let x = 0; x < page.w; x++) {
      sampleBilinear(page, x, srcY, px)
      const o = (y * page.w + x) * 4
      out.pix[o] = px[0]! * fade
      out.pix[o + 1] = px[1]! * fade
      out.pix[o + 2] = px[2]! * fade
      out.pix[o + 3] = px[3]! * fade
    }
  }
  if (r.blur <= 0) return out
  // only the rows under the picture hold the reflection: blur that band alone
  const sigma = r.blur * k * TUNE.reflSigma
  const top = Math.max(0, Math.floor(y1 + dist - 3 * sigma - 2))
  const band = blurImg(out.crop(0, top, out.w, out.h - top), sigma)
  out.pix.fill(0)
  out.pix.set(band.pix, top * out.w * 4)
  return out
}

// ---------- bevel ----------

/** normalized height (0 at the edge, 1 at the inner end) */
export function bevelProfile(prst: string, t: number): number {
  switch (prst) {
    case 'angle':
    case 'slope':
      return t
    case 'relaxedInset':
    case 'softRound':
      return Math.sin((t * Math.PI) / 2)
    case 'hardEdge':
      return Math.min(1, t * 1.5)
    case 'convex':
      return 1 - (1 - t) * (1 - t)
    case 'coolSlant':
      return Math.pow(t, 0.7)
    case 'cross':
      return 1 - Math.abs(2 * t - 1)
    case 'divot':
      return 1 - Math.abs(Math.sin(t * Math.PI))
    default:
      return Math.sqrt(Math.max(0, 1 - (1 - t) * (1 - t)))
  }
}

export function applyBevel(im: Img, s: Spec, k: number): void {
  const b = s.bevelT!
  let bw = b.w * k
  let bh = b.h * k
  if (b.w === 0 && b.h === 0) bw = bh = 76200 * k
  if (bw < 0.5) return
  const a = im.alpha()
  const sd = signedDistance(a)
  const hgt = new Float32Array(sd.length)
  for (let i = 0; i < sd.length; i++) hgt[i] = bevelProfile(b.prst, clamp01(sd[i]! / bw)) * bh
  const az =
    (TUNE.bevelAzimuth + (s.scene.lightRev / 60000 - 120) * TUNE.bevelRevGain - s.rot) * DEG
  const el = TUNE.bevelElev * DEG
  const L = [Math.sin(az) * Math.cos(el), -Math.cos(az) * Math.cos(el), Math.sin(el)] as const
  const { w, h } = im
  const at = (x: number, y: number) =>
    hgt[Math.min(Math.max(y, 0), h - 1) * w + Math.min(Math.max(x, 0), w - 1)]!
  const p = im.pix
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const i = y * w + x
      if (a.v[i]! <= 0 || sd[i]! > bw + 1) continue
      let nx = -(at(x + 1, y) - at(x - 1, y)) / 2
      let ny = -(at(x, y + 1) - at(x, y - 1)) / 2
      let nz = 1
      const nn = Math.hypot(nx, ny, nz)
      nx /= nn
      ny /= nn
      nz /= nn
      const dot = nx * L[0] + ny * L[1] + nz * L[2]
      const diff = (dot - L[2]) * TUNE.bevelLight
      const al = p[i * 4 + 3]!
      if (diff > 0) {
        const f = Math.min(diff, 1)
        for (let c = 0; c < 3; c++) p[i * 4 + c]! += (al - p[i * 4 + c]!) * f
      } else {
        const f = Math.min(-diff * TUNE.bevelDark, 1)
        for (let c = 0; c < 3; c++) p[i * 4 + c]! *= 1 - f
      }
    }
  }
}

export type { Path }
