/**
 * Float images for the picture effect renderer: premultiplied RGBA (sRGB
 * encoded, 0..1) and single-channel masks, with resampling, blur and
 * distance transforms.
 */

export class Img {
  readonly pix: Float32Array
  constructor(
    readonly w: number,
    readonly h: number,
    pix?: Float32Array,
  ) {
    this.pix = pix ?? new Float32Array(w * h * 4)
  }

  clone(): Img {
    return new Img(this.w, this.h, this.pix.slice())
  }

  /** from straight-alpha 8 bit RGBA (canvas ImageData layout) */
  static fromRgba8(w: number, h: number, data: Uint8ClampedArray | Uint8Array): Img {
    const out = new Img(w, h)
    const p = out.pix
    for (let i = 0; i < w * h * 4; i += 4) {
      const a = data[i + 3]! / 255
      p[i] = (data[i]! / 255) * a
      p[i + 1] = (data[i + 1]! / 255) * a
      p[i + 2] = (data[i + 2]! / 255) * a
      p[i + 3] = a
    }
    return out
  }

  /** to straight-alpha 8 bit RGBA */
  toRgba8(): Uint8ClampedArray {
    const out = new Uint8ClampedArray(this.w * this.h * 4)
    const p = this.pix
    for (let i = 0; i < out.length; i += 4) {
      let a = p[i + 3]!
      if (a <= 0) continue
      if (a > 1) a = 1
      out[i] = Math.round((p[i]! / a) * 255)
      out[i + 1] = Math.round((p[i + 1]! / a) * 255)
      out[i + 2] = Math.round((p[i + 2]! / a) * 255)
      out[i + 3] = Math.round(a * 255)
    }
    return out
  }

  opaque(): boolean {
    for (let i = 3; i < this.pix.length; i += 4) if (this.pix[i]! < 0.999) return false
    return true
  }

  alpha(): Mask {
    const m = new Mask(this.w, this.h)
    for (let i = 0; i < m.v.length; i++) m.v[i] = this.pix[i * 4 + 3]!
    return m
  }

  /** multiplies every channel by the mask */
  mulMask(m: Mask): void {
    const p = this.pix
    for (let i = 0; i < m.v.length; i++) {
      const v = m.v[i]!
      p[i * 4] *= v
      p[i * 4 + 1] *= v
      p[i * 4 + 2] *= v
      p[i * 4 + 3] *= v
    }
  }

  /** src over this at integer offset */
  over(src: Img, dx: number, dy: number): void {
    const d = this.pix
    const s = src.pix
    for (let y = 0; y < src.h; y++) {
      const ty = y + dy
      if (ty < 0 || ty >= this.h) continue
      for (let x = 0; x < src.w; x++) {
        const tx = x + dx
        if (tx < 0 || tx >= this.w) continue
        const si = (y * src.w + x) * 4
        const sa = s[si + 3]!
        if (sa <= 0) continue
        const di = (ty * this.w + tx) * 4
        const k = 1 - sa
        d[di] = s[si]! + d[di]! * k
        d[di + 1] = s[si + 1]! + d[di + 1]! * k
        d[di + 2] = s[si + 2]! + d[di + 2]! * k
        d[di + 3] = sa + d[di + 3]! * k
      }
    }
  }

  /** paints a solid colour through a mask */
  fillMask(m: Mask, r: number, g: number, b: number, a: number, dx = 0, dy = 0): void {
    const d = this.pix
    for (let y = 0; y < m.h; y++) {
      const ty = y + dy
      if (ty < 0 || ty >= this.h) continue
      for (let x = 0; x < m.w; x++) {
        const tx = x + dx
        if (tx < 0 || tx >= this.w) continue
        const sa = m.v[y * m.w + x]! * a
        if (sa <= 0) continue
        const di = (ty * this.w + tx) * 4
        const k = 1 - sa
        d[di] = r * sa + d[di]! * k
        d[di + 1] = g * sa + d[di + 1]! * k
        d[di + 2] = b * sa + d[di + 2]! * k
        d[di + 3] = sa + d[di + 3]! * k
      }
    }
  }

  /** a sub-rectangle; areas outside the image are transparent */
  crop(x0: number, y0: number, w: number, h: number): Img {
    const out = new Img(w, h)
    const sx0 = Math.max(0, x0)
    const sx1 = Math.min(this.w, x0 + w)
    if (sx1 <= sx0) return out
    for (let y = 0; y < h; y++) {
      const sy = y + y0
      if (sy < 0 || sy >= this.h) continue
      out.pix.set(
        this.pix.subarray((sy * this.w + sx0) * 4, (sy * this.w + sx1) * 4),
        (y * w + sx0 - x0) * 4,
      )
    }
    return out
  }

  /**
   * Lanczos-3 resampling of the source rectangle (sx, sy, sw, sh) — fractional,
   * possibly beyond the image, which reads as transparent — to dw × dh.
   */
  resize(sx: number, sy: number, sw: number, sh: number, dw: number, dh: number): Img {
    dw = Math.max(1, Math.round(dw))
    dh = Math.max(1, Math.round(dh))
    const cx = weights(dw, sx, sw / dw)
    const cy = weights(dh, sy, sh / dh)
    const tmp = new Float32Array(this.h * dw * 4)
    const p = this.pix
    for (let y = 0; y < this.h; y++) {
      for (let x = 0; x < dw; x++) {
        const c = cx[x]!
        let r = 0
        let g = 0
        let b = 0
        let a = 0
        for (let k = 0; k < c.w.length; k++) {
          const s = c.start + k
          if (s < 0 || s >= this.w) continue
          const wk = c.w[k]!
          const i = (y * this.w + s) * 4
          r += p[i]! * wk
          g += p[i + 1]! * wk
          b += p[i + 2]! * wk
          a += p[i + 3]! * wk
        }
        const o = (y * dw + x) * 4
        tmp[o] = r
        tmp[o + 1] = g
        tmp[o + 2] = b
        tmp[o + 3] = a
      }
    }
    const out = new Img(dw, dh)
    const q = out.pix
    for (let y = 0; y < dh; y++) {
      const c = cy[y]!
      for (let x = 0; x < dw; x++) {
        let r = 0
        let g = 0
        let b = 0
        let a = 0
        for (let k = 0; k < c.w.length; k++) {
          const s = c.start + k
          if (s < 0 || s >= this.h) continue
          const wk = c.w[k]!
          const i = (s * dw + x) * 4
          r += tmp[i]! * wk
          g += tmp[i + 1]! * wk
          b += tmp[i + 2]! * wk
          a += tmp[i + 3]! * wk
        }
        const o = (y * dw + x) * 4
        // clamp ringing, keeping colour within alpha
        a = clamp01(a)
        q[o + 3] = a
        q[o] = Math.min(Math.max(r, 0), a)
        q[o + 1] = Math.min(Math.max(g, 0), a)
        q[o + 2] = Math.min(Math.max(b, 0), a)
      }
    }
    return out
  }
}

export class Mask {
  readonly v: Float32Array
  constructor(
    readonly w: number,
    readonly h: number,
    v?: Float32Array,
  ) {
    this.v = v ?? new Float32Array(w * h)
  }

  clone(): Mask {
    return new Mask(this.w, this.h, this.v.slice())
  }
}

export const clamp01 = (v: number): number => (v < 0 ? 0 : v > 1 ? 1 : v)
export const clamp = (v: number, lo: number, hi: number): number => Math.max(lo, Math.min(hi, v))

function lanczos(x: number): number {
  const a = 3
  if (x === 0) return 1
  if (x <= -a || x >= a) return 0
  const px = Math.PI * x
  return (a * Math.sin(px) * Math.sin(px / a)) / (px * px)
}

interface Contrib {
  start: number
  w: Float32Array
}

function weights(dstN: number, offset: number, scaleSrcPerDst: number): Contrib[] {
  const support = 3
  const fscale = scaleSrcPerDst > 1 ? scaleSrcPerDst : 1
  const out: Contrib[] = []
  for (let d = 0; d < dstN; d++) {
    const c = (d + 0.5) * scaleSrcPerDst + offset - 0.5
    const lo = Math.floor(c - support * fscale)
    const hi = Math.ceil(c + support * fscale)
    const tmp: number[] = []
    let sum = 0
    for (let s = lo; s <= hi; s++) {
      const w = lanczos((s - c) / fscale)
      tmp.push(w)
      sum += w
    }
    if (sum === 0) sum = 1
    out.push({ start: lo, w: Float32Array.from(tmp, (w) => w / sum) })
  }
  return out
}

function gaussKernel(sigma: number): Float32Array {
  if (sigma < 0.05) return Float32Array.of(1)
  const r = Math.ceil(sigma * 3)
  const k = new Float32Array(2 * r + 1)
  let sum = 0
  for (let i = -r; i <= r; i++) {
    const v = Math.exp(-(i * i) / (2 * sigma * sigma))
    k[i + r] = v
    sum += v
  }
  for (let i = 0; i < k.length; i++) k[i]! /= sum
  return k
}

/** sigma above which three box passes stand in for the exact kernel */
const BOX_BLUR_SIGMA = 3

/** gaussian blur of a mask; outside the mask counts as 0 */
export function blurMask(m: Mask, sigma: number): Mask {
  if (sigma < 0.05) return m.clone()
  return sigma > BOX_BLUR_SIGMA ? boxBlur3(m, sigma) : kernelBlur(m, sigma)
}

function kernelBlur(m: Mask, sigma: number): Mask {
  const k = gaussKernel(sigma)
  const { w, h } = m
  const tmp = new Float32Array(w * h)
  for (let y = 0; y < h; y++) convolveLine(m.v, tmp, y * w, 1, w, k)
  const out = new Mask(w, h)
  for (let x = 0; x < w; x++) convolveLine(tmp, out.v, x, w, h, k)
  return out
}

/** convolves a line of n values (stride apart) with kernel k; outside counts as 0 */
function convolveLine(
  src: Float32Array,
  dst: Float32Array,
  start: number,
  stride: number,
  n: number,
  k: Float32Array,
): void {
  const r = (k.length - 1) / 2
  for (let i = 0; i < n; i++) {
    let s = 0
    if (i >= r && i + r < n) {
      let p = start + (i - r) * stride
      for (let j = 0; j < k.length; j++, p += stride) s += src[p]! * k[j]!
    } else {
      const lo = Math.max(-r, -i)
      const hi = Math.min(r, n - 1 - i)
      for (let j = lo; j <= hi; j++) s += src[start + (i + j) * stride]! * k[j + r]!
    }
    dst[start + i * stride] = s
  }
}

/** box widths whose three passes match a gaussian of sigma (Kovesi) */
function boxRadii(sigma: number): number[] {
  const n = 3
  const wIdeal = Math.sqrt((12 * sigma * sigma) / n + 1)
  let wl = Math.floor(wIdeal)
  if (wl % 2 === 0) wl--
  const wu = wl + 2
  const mIdeal = (12 * sigma * sigma - n * wl * wl - 4 * n * wl - 3 * n) / (-4 * wl - 4)
  const m = Math.round(mIdeal)
  return Array.from({ length: n }, (_, i) => ((i < m ? wl : wu) - 1) / 2)
}

/** one running-sum box pass along a line of n values, stride apart */
function boxLine(
  src: Float32Array,
  dst: Float32Array,
  start: number,
  stride: number,
  n: number,
  r: number,
): void {
  const inv = 1 / (2 * r + 1)
  let acc = 0
  for (let i = 0; i <= Math.min(r, n - 1); i++) acc += src[start + i * stride]!
  for (let i = 0; i < n; i++) {
    dst[start + i * stride] = acc * inv
    const add = i + r + 1
    const sub = i - r
    if (add < n) acc += src[start + add * stride]!
    if (sub >= 0) acc -= src[start + sub * stride]!
  }
}

function boxBlur3(m: Mask, sigma: number): Mask {
  const { w, h } = m
  const a = m.v.slice()
  const b = new Float32Array(w * h)
  for (const r of boxRadii(sigma)) {
    for (let y = 0; y < h; y++) boxLine(a, b, y * w, 1, w, r)
    for (let x = 0; x < w; x++) boxLine(b, a, x, w, h, r)
  }
  return new Mask(w, h, a)
}

/** gaussian blur of every (premultiplied) channel */
export function blurImg(im: Img, sigma: number): Img {
  const out = new Img(im.w, im.h)
  const n = im.w * im.h
  for (let c = 0; c < 4; c++) {
    const m = new Mask(im.w, im.h)
    for (let i = 0; i < n; i++) m.v[i] = im.pix[i * 4 + c]!
    const b = blurMask(m, sigma)
    for (let i = 0; i < n; i++) out.pix[i * 4 + c] = b.v[i]!
  }
  return out
}

const INF = 1e20

/** Felzenszwalb & Huttenlocher 1-D squared distance transform */
function edt1d(f: Float64Array, n: number, d: Float64Array, v: Int32Array, z: Float64Array): void {
  let k = 0
  v[0] = 0
  z[0] = -INF
  z[1] = INF
  for (let q = 1; q < n; q++) {
    let s = (f[q]! + q * q - (f[v[k]!]! + v[k]! * v[k]!)) / (2 * q - 2 * v[k]!)
    while (s <= z[k]!) {
      k--
      s = (f[q]! + q * q - (f[v[k]!]! + v[k]! * v[k]!)) / (2 * q - 2 * v[k]!)
    }
    k++
    v[k] = q
    z[k] = s
    z[k + 1] = INF
  }
  k = 0
  for (let q = 0; q < n; q++) {
    while (z[k + 1]! < q) k++
    d[q] = (q - v[k]!) * (q - v[k]!) + f[v[k]!]!
  }
}

/** euclidean distance (px) from every pixel to the nearest pixel where inside(i) */
export function distanceTo(w: number, h: number, inside: (i: number) => boolean): Float32Array {
  const g = new Float64Array(w * h)
  for (let i = 0; i < g.length; i++) g[i] = inside(i) ? 0 : INF
  {
    const f = new Float64Array(h)
    const d = new Float64Array(h)
    const v = new Int32Array(h)
    const z = new Float64Array(h + 1)
    for (let x = 0; x < w; x++) {
      for (let y = 0; y < h; y++) f[y] = g[y * w + x]!
      edt1d(f, h, d, v, z)
      for (let y = 0; y < h; y++) g[y * w + x] = d[y]!
    }
  }
  const out = new Float32Array(w * h)
  const f = new Float64Array(w)
  const d = new Float64Array(w)
  const v = new Int32Array(w)
  const z = new Float64Array(w + 1)
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) f[x] = g[y * w + x]!
    edt1d(f, w, d, v, z)
    for (let x = 0; x < w; x++) out[y * w + x] = Math.sqrt(d[x]!)
  }
  return out
}

/** signed distance to an anti-aliased mask's 0.5 iso-line (inside > 0) */
export function signedDistance(m: Mask): Float32Array {
  const toIn = distanceTo(m.w, m.h, (i) => m.v[i]! >= 0.5)
  const toOut = distanceTo(m.w, m.h, (i) => m.v[i]! < 0.5)
  const sd = new Float32Array(m.v.length)
  for (let i = 0; i < m.v.length; i++) {
    const a = m.v[i]!
    sd[i] = a >= 0.5 ? toOut[i]! - 0.5 + (a - 0.5) : -(toIn[i]! - 0.5) + (a - 0.5)
  }
  return sd
}

/** bilinear sample of premultiplied pixels into dst[0..3] */
export function sampleBilinear(im: Img, x: number, y: number, dst: Float32Array | number[]): void {
  const x0 = Math.floor(x)
  const y0 = Math.floor(y)
  const fx = x - x0
  const fy = y - y0
  let r = 0
  let g = 0
  let b = 0
  let a = 0
  for (let j = 0; j < 2; j++) {
    const yy = y0 + j
    if (yy < 0 || yy >= im.h) continue
    const wy = j ? fy : 1 - fy
    for (let i = 0; i < 2; i++) {
      const xx = x0 + i
      if (xx < 0 || xx >= im.w) continue
      const w = (i ? fx : 1 - fx) * wy
      const p = (yy * im.w + xx) * 4
      r += im.pix[p]! * w
      g += im.pix[p + 1]! * w
      b += im.pix[p + 2]! * w
      a += im.pix[p + 3]! * w
    }
  }
  dst[0] = r
  dst[1] = g
  dst[2] = b
  dst[3] = a
}

/** bilinear sample of a mask */
export function sampleMask(m: Mask, x: number, y: number): number {
  const x0 = Math.floor(x)
  const y0 = Math.floor(y)
  const fx = x - x0
  const fy = y - y0
  let s = 0
  for (let j = 0; j < 2; j++) {
    const yy = y0 + j
    if (yy < 0 || yy >= m.h) continue
    const wy = j ? fy : 1 - fy
    for (let i = 0; i < 2; i++) {
      const xx = x0 + i
      if (xx < 0 || xx >= m.w) continue
      s += m.v[yy * m.w + xx]! * (i ? fx : 1 - fx) * wy
    }
  }
  return s
}
