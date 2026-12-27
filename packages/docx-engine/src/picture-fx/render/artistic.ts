/**
 * The 22 artistic effects. Their result is stored in the document, so
 * documents saved with an effect show those pixels; these are used when an
 * effect is applied here. Each takes the effect parameters with their defaults.
 */
import { blurImg, blurMask, clamp01, Img, Mask } from './img'

export class Plane {
  readonly v: Float32Array
  constructor(
    readonly w: number,
    readonly h: number,
    v?: Float32Array,
  ) {
    this.v = v ?? new Float32Array(w * h)
  }

  /** gaussian blur, normalized at the edges */
  blur(sigma: number): Plane {
    const m = blurMask(new Mask(this.w, this.h, this.v), sigma)
    const one = new Mask(this.w, this.h, new Float32Array(this.w * this.h).fill(1))
    const n = blurMask(one, sigma)
    const out = new Plane(this.w, this.h)
    for (let i = 0; i < out.v.length; i++) out.v[i] = m.v[i]! / Math.max(n.v[i]!, 1e-6)
    return out
  }

  at(x: number, y: number): number {
    x = x < 0 ? 0 : x >= this.w ? this.w - 1 : x
    y = y < 0 ? 0 : y >= this.h ? this.h - 1 : y
    return this.v[y * this.w + x]!
  }

  sample(x: number, y: number): number {
    const x0 = Math.floor(x)
    const y0 = Math.floor(y)
    const fx = x - x0
    const fy = y - y0
    return (
      this.at(x0, y0) * (1 - fx) * (1 - fy) +
      this.at(x0 + 1, y0) * fx * (1 - fy) +
      this.at(x0, y0 + 1) * (1 - fx) * fy +
      this.at(x0 + 1, y0 + 1) * fx * fy
    )
  }

  /** gradient magnitude and direction */
  sobel(): { mag: Plane; gx: Plane; gy: Plane } {
    const { w, h } = this
    const mag = new Plane(w, h)
    const gx = new Plane(w, h)
    const gy = new Plane(w, h)
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        const a = this.at(x - 1, y - 1)
        const b = this.at(x, y - 1)
        const c = this.at(x + 1, y - 1)
        const d = this.at(x - 1, y)
        const f = this.at(x + 1, y)
        const g = this.at(x - 1, y + 1)
        const hh = this.at(x, y + 1)
        const k = this.at(x + 1, y + 1)
        const sx = c + 2 * f + k - (a + 2 * d + g)
        const sy = g + 2 * hh + k - (a + 2 * b + c)
        const i = y * w + x
        gx.v[i] = sx
        gy.v[i] = sy
        mag.v[i] = Math.sqrt(sx * sx + sy * sy) / 4
      }
    }
    return { mag, gx, gy }
  }
}

type RGB = [Plane, Plane, Plane]

export function straight(im: Img): RGB {
  const r = new Plane(im.w, im.h)
  const g = new Plane(im.w, im.h)
  const b = new Plane(im.w, im.h)
  for (let i = 0; i < im.w * im.h; i++) {
    const a = im.pix[i * 4 + 3]!
    if (a > 0) {
      r.v[i] = im.pix[i * 4]! / a
      g.v[i] = im.pix[i * 4 + 1]! / a
      b.v[i] = im.pix[i * 4 + 2]! / a
    }
  }
  return [r, g, b]
}

export function setStraight(im: Img, [r, g, b]: RGB): void {
  for (let i = 0; i < im.w * im.h; i++) {
    const a = im.pix[i * 4 + 3]!
    im.pix[i * 4] = clamp01(r.v[i]!) * a
    im.pix[i * 4 + 1] = clamp01(g.v[i]!) * a
    im.pix[i * 4 + 2] = clamp01(b.v[i]!) * a
  }
}

export function luma([r, g, b]: RGB): Plane {
  const l = new Plane(r.w, r.h)
  for (let i = 0; i < l.v.length; i++) l.v[i] = 0.299 * r.v[i]! + 0.587 * g.v[i]! + 0.114 * b.v[i]!
  return l
}

/** deterministic hash noise in [0, 1) */
export function noise(x: number, y: number, seed: number): number {
  let h =
    (Math.imul(x, 374761393) + Math.imul(y, 668265263) + Math.imul(seed, 2246822519 | 0)) >>> 0
  h = Math.imul(h ^ (h >>> 13), 1274126177) >>> 0
  h = (h ^ (h >>> 16)) >>> 0
  return (h & 0xffffff) / 0x1000000
}

function valueNoise(x: number, y: number, seed: number): number {
  const x0 = Math.floor(x)
  const y0 = Math.floor(y)
  const fx = x - x0
  const fy = y - y0
  const sx = fx * fx * (3 - 2 * fx)
  const sy = fy * fy * (3 - 2 * fy)
  const a = noise(x0, y0, seed) * (1 - sx) + noise(x0 + 1, y0, seed) * sx
  const b = noise(x0, y0 + 1, seed) * (1 - sx) + noise(x0 + 1, y0 + 1, seed) * sx
  return a * (1 - sy) + b * sy
}

function fbm(x: number, y: number, seed: number, oct: number): number {
  let s = 0
  let amp = 1
  let tot = 0
  let f = 1
  for (let i = 0; i < oct; i++) {
    s += valueNoise(x * f, y * f, seed + i * 17) * amp
    tot += amp
    amp *= 0.5
    f *= 2
  }
  return s / tot
}

function mapPlanes(
  [r, g, b]: RGB,
  f: (i: number, r: number, g: number, b: number) => [number, number, number],
): void {
  for (let i = 0; i < r.v.length; i++) {
    const [nr, ng, nb] = f(i, r.v[i]!, g.v[i]!, b.v[i]!)
    r.v[i] = nr
    g.v[i] = ng
    b.v[i] = nb
  }
}

const smoothstep = (e0: number, e1: number, x: number): number => {
  const t = clamp01((x - e0) / (e1 - e0))
  return t * t * (3 - 2 * t)
}

type Num = Record<string, number>
const p = (num: Num, k: string, def: number): number => num[k] ?? def
/** feature scale: works on the picture's own pixels */
const unit = (im: Img): number => Math.max(1, Math.min(im.w, im.h) / 400)
const mix = (v: number, orig: number, t: number) => v * (1 - t) + orig * t
const idiv = (a: number, b: number) => Math.floor(a / b)

/** edge-preserving painterly smoothing (box Kuwahara) */
function kuwahara([r, g, b]: RGB, rad: number): RGB {
  const { w, h } = r
  const mk = (src: Float32Array, sq: boolean): Float64Array => {
    const t = new Float64Array((w + 1) * (h + 1))
    for (let y = 0; y < h; y++) {
      let row = 0
      for (let x = 0; x < w; x++) {
        let v = src[y * w + x]!
        if (sq) v *= v
        row += v
        t[(y + 1) * (w + 1) + x + 1] = t[y * (w + 1) + x + 1]! + row
      }
    }
    return t
  }
  const l = luma([r, g, b])
  const IR = mk(r.v, false)
  const IG = mk(g.v, false)
  const IB = mk(b.v, false)
  const IL = mk(l.v, false)
  const IL2 = mk(l.v, true)
  const sum = (t: Float64Array, x0: number, y0: number, x1: number, y1: number) => {
    x0 = Math.max(x0, 0)
    y0 = Math.max(y0, 0)
    x1 = Math.min(x1, w)
    y1 = Math.min(y1, h)
    return (
      t[y1 * (w + 1) + x1]! - t[y0 * (w + 1) + x1]! - t[y1 * (w + 1) + x0]! + t[y0 * (w + 1) + x0]!
    )
  }
  const or = new Plane(w, h)
  const og = new Plane(w, h)
  const ob = new Plane(w, h)
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      let best = Infinity
      let br = 0
      let bg = 0
      let bb = 0
      for (let q = 0; q < 4; q++) {
        const qx0 = q & 1 ? x : x - rad
        const qy0 = q & 2 ? y : y - rad
        const qx1 = qx0 + rad + 1
        const qy1 = qy0 + rad + 1
        const n = (Math.min(qx1, w) - Math.max(qx0, 0)) * (Math.min(qy1, h) - Math.max(qy0, 0))
        if (n <= 0) continue
        const m = sum(IL, qx0, qy0, qx1, qy1) / n
        const v = sum(IL2, qx0, qy0, qx1, qy1) / n - m * m
        if (v < best) {
          best = v
          br = sum(IR, qx0, qy0, qx1, qy1) / n
          bg = sum(IG, qx0, qy0, qx1, qy1) / n
          bb = sum(IB, qx0, qy0, qx1, qy1) / n
        }
      }
      const i = y * w + x
      or.v[i] = br
      og.v[i] = bg
      ob.v[i] = bb
    }
  }
  return [or, og, ob]
}

const xy = (i: number, w: number): [number, number] => [i % w, Math.floor(i / w)]

function artBlur(im: Img, num: Num): void {
  const b = blurImg(im, p(num, 'radius', 10) * 0.5 * unit(im))
  im.pix.set(b.pix)
}

function artCement(im: Img, num: Num): void {
  const trans = p(num, 'trans', 0) / 100
  const crack = p(num, 'crackSpacing', 20)
  const u = unit(im)
  const rgb = straight(im)
  const l = luma(rgb).blur(1.2 * u)
  const { mag } = l.sobel()
  const sc = 1 / (crack * 0.35 * u)
  const w = rgb[0].w
  mapPlanes(rgb, (i, rr, gg, bb) => {
    const [x, y] = xy(i, w)
    const tex = fbm(x * sc * 4, y * sc * 4, 7, 4)
    const cr = Math.abs(fbm(x * sc, y * sc, 31, 3) - 0.5) * 2
    const crackLine = 1 - smoothstep(0, 0.06, cr)
    let v = l.v[i]! * 0.75 + 0.25 * tex
    v -= crackLine * 0.35
    v -= mag.v[i]! * 1.5
    v = 0.45 + (v - 0.5) * 0.9
    const gray = clamp01(v)
    return [mix(gray, rr, trans), mix(gray, gg, trans), mix(gray, bb, trans)]
  })
  setStraight(im, rgb)
}

function artChalk(im: Img, num: Num): void {
  const trans = p(num, 'trans', 0) / 100
  const pressure = p(num, 'pressure', 2) / 4
  const u = unit(im)
  const rgb = straight(im)
  const l = luma(rgb)
  const { mag, gx, gy } = l.blur(0.8 * u).sobel()
  const bg = l.blur(3 * u)
  const w = rgb[0].w
  const gs = Math.max(1, Math.floor(u))
  mapPlanes(rgb, (i, rr, gg, bb) => {
    const [x, y] = xy(i, w)
    const grain = noise(idiv(x, gs), idiv(y, gs), 3)
    const dir = Math.atan2(gy.v[i]!, gx.v[i]!)
    const stroke =
      0.5 + 0.5 * Math.sin(((x * 0.35) / u) * Math.cos(dir) + ((y * 0.35) / u) * Math.sin(dir))
    const edge = smoothstep(0.03, 0.25, mag.v[i]!) * (0.6 + 0.4 * pressure)
    const v = clamp01(bg.v[i]! * 0.55 + 0.1 + edge * 0.6 * stroke + (grain - 0.5) * 0.25)
    return [
      mix(rr * 0.35 + v * 0.65, rr, trans),
      mix(gg * 0.35 + v * 0.65, gg, trans),
      mix(bb * 0.35 + v * 0.65, bb, trans),
    ]
  })
  setStraight(im, rgb)
}

function artCrisscross(im: Img, num: Num): void {
  // tones lifted (0.78x + 0.23) under a fine crossed etching, stronger in the darks
  const trans = p(num, 'trans', 0) / 100
  const pressure = p(num, 'pressure', 2)
  const rgb = straight(im)
  const s: RGB = [rgb[0].blur(0.7), rgb[1].blur(0.7), rgb[2].blur(0.7)]
  const l = luma(s)
  const period = 8
  const w = rgb[0].w
  mapPlanes(rgb, (i, rr, gg, bb) => {
    const [x, y] = xy(i, w)
    const hh = (Math.cos((2 * Math.PI * x) / period) + Math.cos((2 * Math.PI * y) / period)) * 0.5
    const d = Math.cos((2 * Math.PI * (x + y)) / period)
    const amp = (0.018 + 0.03 * (1 - l.v[i]!)) * (0.6 + 0.2 * pressure)
    const t = (hh * 0.7 + d * 0.3) * amp
    const f = (c: number) => 0.78 * c + 0.23 + t
    return [
      mix(f(s[0].v[i]!), rr, trans),
      mix(f(s[1].v[i]!), gg, trans),
      mix(f(s[2].v[i]!), bb, trans),
    ]
  })
  setStraight(im, rgb)
}

function artCutout(im: Img, num: Num): void {
  const shades = Math.max(1, Math.trunc(p(num, 'numberOfShades', 4)))
  const u = unit(im)
  const rgb = straight(im)
  const s: RGB = [rgb[0].blur(1.5 * u), rgb[1].blur(1.5 * u), rgb[2].blur(1.5 * u)]
  const l = luma(s)
  const n = shades + 1
  mapPlanes(rgb, (i) => {
    const q = clamp01(Math.floor(l.v[i]! * n) / (n - 1))
    // keep a touch of the colour
    return [
      q + (s[0].v[i]! - l.v[i]!) * 0.15,
      q + (s[1].v[i]! - l.v[i]!) * 0.15,
      q + (s[2].v[i]! - l.v[i]!) * 0.15,
    ]
  })
  setStraight(im, rgb)
}

function artFilmGrain(im: Img, num: Num): void {
  const grain = (num.intensity ?? p(num, 'grainSize', 25)) / 100
  const u = unit(im)
  const rgb = straight(im)
  const w = rgb[0].w
  const s = Math.max(1, Math.floor(u))
  mapPlanes(rgb, (i, rr, gg, bb) => {
    const [x, y] = xy(i, w)
    const X = idiv(x, s)
    const Y = idiv(y, s)
    const n =
      (noise(X, Y, 11) + noise(X + 1, Y, 11) + noise(X, Y + 1, 11) + noise(X + 1, Y + 1, 11)) / 4
    const d = (n - 0.5) * (0.25 + grain * 0.6)
    const l = 0.299 * rr + 0.587 * gg + 0.114 * bb
    const f = (c: number) => (l * 0.25 + c * 0.75 - 0.5) * 1.08 + 0.5 + d
    return [f(rr), f(gg), f(bb)]
  })
  setStraight(im, rgb)
}

function artGlass(im: Img, num: Num): void {
  const scaling = p(num, 'scaling', 5)
  const u = unit(im)
  const rgb = straight(im)
  const o = rgb.map((pl) => new Plane(pl.w, pl.h, pl.v.slice())) as RGB
  const amp = (2 + scaling) * u
  const sc = 0.08 / u
  const w = rgb[0].w
  mapPlanes(rgb, (i) => {
    const [x, y] = xy(i, w)
    const dx = (fbm(x * sc, y * sc, 5, 2) - 0.5) * 2 * amp
    const dy = (fbm(x * sc, y * sc, 9, 2) - 0.5) * 2 * amp
    return [o[0].sample(x + dx, y + dy), o[1].sample(x + dx, y + dy), o[2].sample(x + dx, y + dy)]
  })
  setStraight(im, rgb)
}

function artGlowDiffused(im: Img, num: Num): void {
  const intensity = p(num, 'intensity', 2) / 10
  const u = unit(im)
  const rgb = straight(im)
  const glow = luma(rgb).blur(4 * u)
  const w = rgb[0].w
  mapPlanes(rgb, (i, rr, gg, bb) => {
    const [x, y] = xy(i, w)
    const wgt = smoothstep(0.35, 1, glow.v[i]!) * (0.6 + intensity) + noise(x, y, 21) * 0.08
    const f = (c: number) => c * 0.8 + 0.1 + wgt * 0.45
    return [f(rr), f(gg), f(bb)]
  })
  setStraight(im, rgb)
}

function artGlowEdges(im: Img, num: Num): void {
  const width = p(num, 'width', 2)
  const bright = p(num, 'brightness', 5) / 10
  const u = unit(im)
  const rgb = straight(im)
  const sig = (0.6 * u * width) / 2
  const [mr, mg, mb] = rgb.map((pl) => pl.blur(sig).sobel().mag) as RGB
  const k = 2.5 + bright * 3
  mapPlanes(rgb, (i) => [mr.v[i]! * k, mg.v[i]! * k, mb.v[i]! * k])
  setStraight(im, rgb)
}

function artLightScreen(im: Img, num: Num): void {
  const trans = p(num, 'trans', 0) / 100
  const grid = p(num, 'gridSize', 3)
  const u = unit(im)
  const rgb = straight(im)
  const cell = (3 + grid * 1.5) * u
  const w = rgb[0].w
  mapPlanes(rgb, (i, rr, gg, bb) => {
    const [x, y] = xy(i, w)
    const gx = Math.abs((x % cell) - cell / 2) / (cell / 2)
    const gy = Math.abs((y % cell) - cell / 2) / (cell / 2)
    const m = Math.max(gx, gy)
    const screen = 1 - 0.35 * m * m
    const l = 0.299 * rr + 0.587 * gg + 0.114 * bb
    const f = (c: number) => (c * 0.6 + l * 0.4 + 0.25) * screen
    return [mix(f(rr), rr, trans), mix(f(gg), gg, trans), mix(f(bb), bb, trans)]
  })
  setStraight(im, rgb)
}

function artLineDrawing(im: Img, num: Num): void {
  const trans = p(num, 'trans', 0) / 100
  const pencil = p(num, 'pencilSize', 5)
  const u = unit(im)
  const rgb = straight(im)
  const { mag } = luma(rgb)
    .blur(0.6 * u * (pencil / 5))
    .sobel()
  mapPlanes(rgb, (i, rr, gg, bb) => {
    const v = 1 - smoothstep(0.02, 0.12, mag.v[i]!) * 0.95
    return [mix(v, rr, trans), mix(v, gg, trans), mix(v, bb, trans)]
  })
  setStraight(im, rgb)
}

function artMarker(im: Img, num: Num): void {
  const size = p(num, 'size', 3)
  const u = unit(im)
  const rgb = straight(im)
  const s = kuwahara(rgb, Math.trunc(Math.max(2, size * u * 0.8)))
  const l = luma(s)
  const { mag } = l.sobel()
  mapPlanes(rgb, (i) => {
    const e = 1 - smoothstep(0.04, 0.2, mag.v[i]!) * 0.6
    const sat = (c: number) => (l.v[i]! + (c - l.v[i]!) * 1.35) * e
    return [sat(s[0].v[i]!), sat(s[1].v[i]!), sat(s[2].v[i]!)]
  })
  setStraight(im, rgb)
}

function artMosaicBubbles(im: Img, num: Num): void {
  const pressure = p(num, 'pressure', 6)
  const trans = p(num, 'trans', 0) / 100
  const u = unit(im)
  const rgb = straight(im)
  const sz = (3 + pressure * 0.5) * u
  const s = rgb.map((pl) => pl.blur(sz * 0.4)) as RGB
  const w = rgb[0].w
  mapPlanes(rgb, (i, rr, gg, bb) => {
    const [x, y] = xy(i, w)
    const cx = Math.floor(x / sz) * sz
    const cy = Math.floor(y / sz) * sz
    const jx = noise(Math.trunc(cx), Math.trunc(cy), 41) * sz
    const jy = noise(Math.trunc(cx), Math.trunc(cy), 43) * sz
    const d = Math.hypot(x - cx - jx / 2 - sz / 4, y - cy - jy / 2 - sz / 4) / (sz * 0.6)
    const ring = Math.max(0, 1 - Math.abs(d - 0.8) * 4) * 0.18
    const f = (c: number, sv: number) => sv * 0.7 + c * 0.3 + ring
    return [
      mix(f(rr, s[0].v[i]!), rr, trans),
      mix(f(gg, s[1].v[i]!), gg, trans),
      mix(f(bb, s[2].v[i]!), bb, trans),
    ]
  })
  setStraight(im, rgb)
}

function artPaintStrokes(im: Img, num: Num): void {
  const intensity = p(num, 'intensity', 7)
  const u = unit(im)
  const rgb = straight(im)
  const s = kuwahara(rgb, Math.trunc(Math.max(2, (2 + intensity * 0.3) * u)))
  const { gx, gy } = luma(s)
    .blur(2 * u)
    .sobel()
  const w = rgb[0].w
  mapPlanes(rgb, (i) => {
    const [x, y] = xy(i, w)
    const ang = Math.atan2(gy.v[i]!, gx.v[i]!) + Math.PI / 2
    const d = Math.sin(((x * Math.cos(ang) + y * Math.sin(ang)) * 0.9) / u) * 0.05
    return [s[0].v[i]! + d, s[1].v[i]! + d, s[2].v[i]! + d]
  })
  setStraight(im, rgb)
}

function artPaintBrush(im: Img, num: Num): void {
  const size = p(num, 'brushSize', 3)
  const u = unit(im)
  const rgb = straight(im)
  const s = kuwahara(rgb, Math.trunc(Math.max(2, size * u)))
  const w = rgb[0].w
  const gs = Math.max(1, Math.floor(2 * u))
  mapPlanes(rgb, (i) => {
    const [x, y] = xy(i, w)
    const n = (noise(idiv(x, gs), idiv(y, gs), 51) - 0.5) * 0.06
    return [s[0].v[i]! + n, s[1].v[i]! + n, s[2].v[i]! + n]
  })
  setStraight(im, rgb)
}

function artPastels(im: Img, num: Num): void {
  const scaling = p(num, 'scaling', 50)
  const u = unit(im)
  const rgb = straight(im)
  const s = kuwahara(rgb, Math.trunc(Math.max(2, (1 + scaling / 25) * u)))
  const l = luma(s)
  const { mag } = l.sobel()
  mapPlanes(rgb, (i) => {
    const e = smoothstep(0.03, 0.2, mag.v[i]!) * 0.25
    const f = (c: number) => (l.v[i]! + (c - l.v[i]!) * 1.1) * 0.92 + 0.08 - e
    return [f(s[0].v[i]!), f(s[1].v[i]!), f(s[2].v[i]!)]
  })
  setStraight(im, rgb)
}

/** colour dodge of the inverted blur: the sketch */
function pencilBase(im: Img, size: number): [Plane, RGB] {
  const u = unit(im)
  const rgb = straight(im)
  const l = luma(rgb)
  const inv = new Plane(
    l.w,
    l.h,
    l.v.map((v) => 1 - v),
  )
  const bl = inv.blur((1.5 + size * 0.4) * u)
  const sk = new Plane(l.w, l.h)
  for (let i = 0; i < sk.v.length; i++) {
    const d = 1 - bl.v[i]!
    sk.v[i] = d <= 0.001 ? 1 : clamp01(l.v[i]! / d)
  }
  return [sk, rgb]
}

function artPencilGray(im: Img, num: Num): void {
  const [sk, rgb] = pencilBase(im, p(num, 'pencilSize', 5))
  const u = unit(im)
  const w = rgb[0].w
  mapPlanes(rgb, (i) => {
    const [x, y] = xy(i, w)
    // diagonal pencil texture in the mid tones
    const hh = (Math.abs(((x + y * 0.6) % (4 * u)) - 2 * u) / (2 * u)) * 0.12
    let v = sk.v[i]!
    v = v * v * 0.9 + 0.1 * v
    if (v < 0.95) v -= hh * (1 - v)
    return [v, v, v]
  })
  setStraight(im, rgb)
}

function artPencilSketch(im: Img, num: Num): void {
  const trans = p(num, 'trans', 0) / 100
  const [sk, rgb] = pencilBase(im, p(num, 'pencilSize', 5))
  mapPlanes(rgb, (i, rr, gg, bb) => {
    const v = sk.v[i]! * sk.v[i]!
    const f = (c: number) => v * (0.7 + 0.3 * c)
    return [mix(f(rr), rr, trans), mix(f(gg), gg, trans), mix(f(bb), bb, trans)]
  })
  setStraight(im, rgb)
}

function artPhotocopy(im: Img, num: Num): void {
  const trans = p(num, 'trans', 0) / 100
  const detail = p(num, 'detail', 3)
  const u = unit(im)
  const rgb = straight(im)
  const l = luma(rgb)
  const bl = l.blur(2.5 * u)
  mapPlanes(rgb, (i, rr, gg, bb) => {
    // high-pass threshold: dark detail stays, flat areas go white
    const d = l.v[i]! - bl.v[i]!
    let v = 1 - smoothstep(0.02, 0.1 + 0.01 * (6 - detail), -d)
    const dark = 1 - smoothstep(0.08, 0.3, l.v[i]!)
    v = Math.min(v, 1 - dark)
    return [mix(v, rr, trans), mix(v, gg, trans), mix(v, bb, trans)]
  })
  setStraight(im, rgb)
}

function artPlasticWrap(im: Img, num: Num): void {
  const trans = p(num, 'trans', 0) / 100
  const smooth = p(num, 'smoothness', 5)
  const u = unit(im)
  const rgb = straight(im)
  const { gx, gy } = luma(rgb)
    .blur((1 + smooth * 0.4) * u)
    .sobel()
  mapPlanes(rgb, (i, rr, gg, bb) => {
    const nx = -gx.v[i]! * 6
    const ny = -gy.v[i]! * 6
    const n = Math.sqrt(nx * nx + ny * ny + 1)
    const spec = Math.pow(Math.max(0, (nx * -0.5 + ny * -0.5 + 0.7) / n), 18)
    const f = (c: number) => c * 0.8 + spec * 0.9
    return [mix(f(rr), rr, trans), mix(f(gg), gg, trans), mix(f(bb), bb, trans)]
  })
  setStraight(im, rgb)
}

function artTexturizer(im: Img, num: Num): void {
  const trans = p(num, 'trans', 0) / 100
  const scaling = p(num, 'scaling', 100)
  const u = unit(im)
  const rgb = straight(im)
  const sc = ((0.25 / u) * 100) / Math.max(scaling, 10)
  const w = rgb[0].w
  mapPlanes(rgb, (i, rr, gg, bb) => {
    const [x, y] = xy(i, w)
    const t =
      Math.sin(x * sc * 3) * Math.sin(y * sc * 3) * 0.06 + (fbm(x * sc, y * sc, 61, 3) - 0.5) * 0.12
    return [mix(rr + t, rr, trans), mix(gg + t, gg, trans), mix(bb + t, bb, trans)]
  })
  setStraight(im, rgb)
}

function artWatercolor(im: Img, num: Num): void {
  const trans = p(num, 'trans', 0) / 100
  const brush = p(num, 'brushSize', 2)
  const u = unit(im)
  const rgb = straight(im)
  const s = kuwahara(rgb, Math.trunc(Math.max(2, (2 + brush) * u)))
  const l = luma(s)
  const { mag } = l.sobel()
  const w = rgb[0].w
  mapPlanes(rgb, (i, rr, gg, bb) => {
    const [x, y] = xy(i, w)
    const paper = (fbm((x * 0.06) / u, (y * 0.06) / u, 71, 3) - 0.5) * 0.12
    const edge = smoothstep(0.03, 0.18, mag.v[i]!) * 0.25
    const f = (c: number) => (l.v[i]! + (c - l.v[i]!) * 1.2) * 0.9 + 0.1 + paper - edge
    return [
      mix(f(s[0].v[i]!), rr, trans),
      mix(f(s[1].v[i]!), gg, trans),
      mix(f(s[2].v[i]!), bb, trans),
    ]
  })
  setStraight(im, rgb)
}

const ARTISTIC: Record<string, (im: Img, num: Num) => void> = {
  artisticBlur: artBlur,
  artisticCement: artCement,
  artisticChalkSketch: artChalk,
  artisticCrisscrossEtching: artCrisscross,
  artisticCutout: artCutout,
  artisticFilmGrain: artFilmGrain,
  artisticGlass: artGlass,
  artisticGlowDiffused: artGlowDiffused,
  artisticGlowEdges: artGlowEdges,
  artisticLightScreen: artLightScreen,
  artisticLineDrawing: artLineDrawing,
  artisticMarker: artMarker,
  artisticMosiaicBubbles: artMosaicBubbles,
  artisticPaintStrokes: artPaintStrokes,
  artisticPaintBrush: artPaintBrush,
  artisticPastelsSmooth: artPastels,
  artisticPencilGrayscale: artPencilGray,
  artisticPencilSketch: artPencilSketch,
  artisticPhotocopy: artPhotocopy,
  artisticPlasticWrap: artPlasticWrap,
  artisticTexturizer: artTexturizer,
  artisticWatercolorSponge: artWatercolor,
}

/** applies one of the artistic effects in place; unknown names are ignored */
export function artistic(im: Img, kind: string, num: Num): void {
  ARTISTIC[kind]?.(im, num)
}
