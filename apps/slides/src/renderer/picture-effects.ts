/**
 * Picture image effects worked out on pixels: Color Saturation, Color Tone and
 * the artistic effects. The result is stored as the picture's main image (as
 * PowerPoint does), so this is document data and never follows the UI theme.
 * The artistic effects are this app's own renderings of PowerPoint's.
 */
import type { PictureImageEffects } from '../shared/ipc'

type Px = Uint8ClampedArray
export type ArtisticName = NonNullable<PictureImageEffects['artistic']>['name']

const clamp = (v: number) => (v < 0 ? 0 : v > 255 ? 255 : v)
const luma = (r: number, g: number, b: number) => 0.299 * r + 0.587 * g + 0.114 * b

/** s: 0 is grey, 1 leaves the picture, up to 4 */
export function saturatePixels(px: Px, s: number): void {
  for (let i = 0; i < px.length; i += 4) {
    const l = luma(px[i]!, px[i + 1]!, px[i + 2]!)
    px[i] = clamp(l + (px[i]! - l) * s)
    px[i + 1] = clamp(l + (px[i + 1]! - l) * s)
    px[i + 2] = clamp(l + (px[i + 2]! - l) * s)
  }
}

/** the colour of a black body at `kelvin`, each channel 0..1 */
function blackBody(kelvin: number): [number, number, number] {
  const t = kelvin / 100
  const r = t <= 66 ? 255 : 329.698727446 * Math.pow(t - 60, -0.1332047592)
  const g =
    t <= 66
      ? 99.4708025861 * Math.log(t) - 161.1195681661
      : 288.1221695283 * Math.pow(t - 60, -0.0755148492)
  const b = t >= 66 ? 255 : t <= 19 ? 0 : 138.5177312231 * Math.log(t - 10) - 305.0447927307
  return [clamp(r) / 255, clamp(g) / 255, clamp(b) / 255]
}

/** PowerPoint's Color Tone: below 6500 K the picture turns cooler, above it warmer */
export function temperatureGains(kelvin: number): [number, number, number] {
  const k = Math.max(1500, Math.min(11500, kelvin))
  // the tone moves the other way from the light it names (4700 K is the blue end),
  // by the same step on the mired scale
  const light = blackBody(1e6 / (2e6 / 6500 - 1e6 / k))
  const ref = blackBody(6500)
  const g = [light[0] / ref[0], light[1] / ref[1], light[2] / ref[2]] as [number, number, number]
  const l = luma(g[0], g[1], g[2])
  return [g[0] / l, g[1] / l, g[2] / l]
}

export function temperaturePixels(px: Px, kelvin: number): void {
  const [r, g, b] = temperatureGains(kelvin)
  for (let i = 0; i < px.length; i += 4) {
    px[i] = clamp(px[i]! * r)
    px[i + 1] = clamp(px[i + 1]! * g)
    px[i + 2] = clamp(px[i + 2]! * b)
  }
}

/** the same grain for the same pixel every time, so a re-render matches the saved image */
const grain = (x: number, y: number, seed = 0) => {
  let h = (x * 374761393 + y * 668265263 + seed * 2147483647) | 0
  h = Math.imul(h ^ (h >>> 13), 1274126177)
  return ((h ^ (h >>> 16)) >>> 0) / 4294967295
}

/** two box passes per axis: close to a Gaussian of that radius */
function blur(src: Px, w: number, h: number, radius: number): Px {
  const r = Math.max(1, Math.round(radius))
  const a = new Uint8ClampedArray(src)
  const b = new Uint8ClampedArray(src.length)
  const pass = (from: Px, to: Px, horizontal: boolean) => {
    const outer = horizontal ? h : w
    const inner = horizontal ? w : h
    const step = horizontal ? 4 : w * 4
    const span = 2 * r + 1
    for (let o = 0; o < outer; o++) {
      const base = horizontal ? o * w * 4 : o * 4
      for (let c = 0; c < 4; c++) {
        let sum = 0
        for (let k = -r; k <= r; k++)
          sum += from[base + Math.min(inner - 1, Math.max(0, k)) * step + c]!
        for (let i = 0; i < inner; i++) {
          to[base + i * step + c] = sum / span
          const add = Math.min(inner - 1, i + r + 1)
          const drop = Math.max(0, i - r)
          sum += from[base + add * step + c]! - from[base + drop * step + c]!
        }
      }
    }
  }
  for (let n = 0; n < 2; n++) {
    pass(a, b, true)
    pass(b, a, false)
  }
  return a
}

function greyOf(px: Px): Float32Array {
  const g = new Float32Array(px.length / 4)
  for (let i = 0, j = 0; i < px.length; i += 4, j++) g[j] = luma(px[i]!, px[i + 1]!, px[i + 2]!)
  return g
}

/** Sobel edge strength of the grey image, 0..255 */
function edges(g: Float32Array, w: number, h: number): Float32Array {
  const out = new Float32Array(g.length)
  const at = (x: number, y: number) =>
    g[Math.min(h - 1, Math.max(0, y)) * w + Math.min(w - 1, Math.max(0, x))]!
  for (let y = 0; y < h; y++)
    for (let x = 0; x < w; x++) {
      const gx =
        at(x + 1, y - 1) +
        2 * at(x + 1, y) +
        at(x + 1, y + 1) -
        at(x - 1, y - 1) -
        2 * at(x - 1, y) -
        at(x - 1, y + 1)
      const gy =
        at(x - 1, y + 1) +
        2 * at(x, y + 1) +
        at(x + 1, y + 1) -
        at(x - 1, y - 1) -
        2 * at(x, y - 1) -
        at(x + 1, y - 1)
      out[y * w + x] = Math.min(255, Math.hypot(gx, gy))
    }
  return out
}

const posterize = (v: number, levels: number) =>
  Math.round((v / 255) * (levels - 1)) * (255 / (levels - 1))

function setGrey(px: Px, j: number, v: number): void {
  px[j * 4] = px[j * 4 + 1] = px[j * 4 + 2] = clamp(v)
}

function eachPixel(w: number, h: number, fn: (x: number, y: number, j: number) => void): void {
  for (let y = 0, j = 0; y < h; y++) for (let x = 0; x < w; x++, j++) fn(x, y, j)
}

/** pencil look: the grey image dodged by its own blurred negative */
function sketch(px: Px, w: number, h: number, u: number): Float32Array {
  const g = greyOf(px)
  const soft = greyOf(blur(px, w, h, 3 * u))
  const out = new Float32Array(g.length)
  for (let j = 0; j < g.length; j++) out[j] = Math.min(255, (g[j]! * 255) / Math.max(1, soft[j]!))
  return out
}

/** One artistic effect, in place. `w`×`h` is the pixel grid of `px` (RGBA). */
export function artisticPixels(px: Px, w: number, h: number, name: ArtisticName): void {
  // strokes and grain keep their share of the picture at any resolution
  const u = Math.max(1, Math.round(Math.max(w, h) / 400))
  const src = new Uint8ClampedArray(px)
  const rgb = (j: number, fn: (v: number, c: number) => number) => {
    for (let c = 0; c < 3; c++) px[j * 4 + c] = clamp(fn(src[j * 4 + c]!, c))
  }
  switch (name) {
    case 'artisticBlur': {
      const soft = blur(src, w, h, 5 * u)
      eachPixel(w, h, (_x, _y, j) => rgb(j, (_v, c) => soft[j * 4 + c]!))
      break
    }
    case 'artisticPencilGrayscale': {
      const s = sketch(src, w, h, u)
      eachPixel(w, h, (_x, _y, j) => setGrey(px, j, 255 - (255 - s[j]!) * 1.6))
      break
    }
    case 'artisticPencilSketch': {
      const s = sketch(src, w, h, u)
      eachPixel(w, h, (x, y, j) => {
        const hatch = (Math.floor((x + y) / u) % 3 === 0 ? 0.75 : 1) * (0.9 + 0.1 * grain(x, y))
        setGrey(px, j, 255 - (255 - s[j]!) * 2.4 * hatch)
      })
      break
    }
    case 'artisticLineDrawing': {
      const e = edges(greyOf(blur(src, w, h, u)), w, h)
      eachPixel(w, h, (_x, _y, j) => setGrey(px, j, 255 - e[j]! * 2.2))
      break
    }
    case 'artisticChalkSketch': {
      const e = edges(greyOf(blur(src, w, h, u)), w, h)
      const g = greyOf(src)
      eachPixel(w, h, (x, y, j) =>
        setGrey(px, j, 70 + g[j]! * 0.25 + e[j]! * 1.5 * (0.6 + 0.4 * grain(x, y))),
      )
      break
    }
    case 'artisticPhotocopy': {
      const e = edges(greyOf(blur(src, w, h, u)), w, h)
      const g = greyOf(src)
      eachPixel(w, h, (_x, _y, j) => setGrey(px, j, (g[j]! < 70 ? 40 : 255) - e[j]! * 1.8))
      break
    }
    case 'artisticGlowEdges': {
      const soft = blur(src, w, h, u)
      const e = edges(greyOf(soft), w, h)
      eachPixel(w, h, (_x, _y, j) => {
        const k = Math.min(1, e[j]! / 90)
        rgb(j, (_v, c) => (soft[j * 4 + c]! * 0.6 + 100) * k)
      })
      break
    }
    case 'artisticMarker': {
      const soft = blur(src, w, h, 2 * u)
      const e = edges(greyOf(soft), w, h)
      eachPixel(w, h, (_x, _y, j) => {
        const dark = 1 - Math.min(1, e[j]! / 160)
        rgb(j, (_v, c) => posterize(soft[j * 4 + c]!, 6) * dark)
      })
      saturatePixels(px, 1.4)
      break
    }
    case 'artisticCutout': {
      const soft = blur(src, w, h, 4 * u)
      eachPixel(w, h, (_x, _y, j) => rgb(j, (_v, c) => posterize(soft[j * 4 + c]!, 4)))
      break
    }
    case 'artisticPaintBrush': {
      const soft = blur(src, w, h, 2 * u)
      eachPixel(w, h, (_x, _y, j) => rgb(j, (_v, c) => posterize(soft[j * 4 + c]!, 10)))
      saturatePixels(px, 1.2)
      break
    }
    case 'artisticPaintStrokes': {
      // smeared along one diagonal, the way a loaded brush drags
      const len = 4 * u
      eachPixel(w, h, (x, y, j) => {
        const acc = [0, 0, 0]
        for (let k = -len; k <= len; k++) {
          const xx = Math.min(w - 1, Math.max(0, x + k))
          const yy = Math.min(h - 1, Math.max(0, y + k))
          for (let c = 0; c < 3; c++) acc[c] = acc[c]! + src[(yy * w + xx) * 4 + c]!
        }
        rgb(j, (_v, c) => (acc[c]! / (2 * len + 1) - 128) * 1.25 + 128)
      })
      saturatePixels(px, 1.3)
      break
    }
    case 'artisticWatercolorSponge': {
      const soft = blur(src, w, h, 3 * u)
      eachPixel(w, h, (x, y, j) => {
        const blot = 0.9 + 0.2 * grain(Math.floor(x / (3 * u)), Math.floor(y / (3 * u)))
        rgb(j, (_v, c) => posterize(soft[j * 4 + c]!, 8) * blot)
      })
      break
    }
    case 'artisticPastelsSmooth': {
      const soft = blur(src, w, h, 2 * u)
      eachPixel(w, h, (x, y, j) =>
        rgb(j, (_v, c) => soft[j * 4 + c]! * 0.8 + 45 + 12 * (grain(x, y) - 0.5)),
      )
      saturatePixels(px, 0.85)
      break
    }
    case 'artisticGlowDiffused': {
      const soft = blur(src, w, h, 4 * u)
      // screen: the blurred lights spread over the picture
      eachPixel(w, h, (_x, _y, j) =>
        rgb(j, (v, c) => 255 - ((255 - v) * (255 - soft[j * 4 + c]! * 0.7)) / 255),
      )
      break
    }
    case 'artisticFilmGrain': {
      eachPixel(w, h, (x, y, j) => {
        const n = (grain(Math.floor(x / u), Math.floor(y / u)) - 0.5) * 70
        rgb(j, (v) => v + n)
      })
      break
    }
    case 'artisticCement': {
      const e = edges(greyOf(src), w, h)
      const g = greyOf(src)
      eachPixel(w, h, (x, y, j) => {
        const n = (grain(Math.floor(x / u), Math.floor(y / u), 3) - 0.5) * 50
        rgb(j, (v) => (v + g[j]!) / 2 + n - e[j]! * 0.4)
      })
      break
    }
    case 'artisticTexturizer': {
      const p = 4 * u
      eachPixel(w, h, (x, y, j) => {
        const weave =
          0.86 +
          0.14 *
            Math.sin((x / p) * Math.PI) *
            Math.sin((y / p) * Math.PI + (x % (2 * p) < p ? 0 : 1))
        rgb(j, (v) => v * weave)
      })
      break
    }
    case 'artisticLightScreen': {
      const p = 6 * u
      eachPixel(w, h, (x, y, j) => {
        const line = x % p < u || y % p < u
        rgb(j, (v) => (line ? v * 0.55 + 115 : v * 0.9 + 25))
      })
      break
    }
    case 'artisticMosiaicBubbles': {
      const p = 8 * u
      eachPixel(w, h, (x, y, j) => {
        const cx = Math.min(w - 1, Math.floor(x / p) * p + (p >> 1))
        const cy = Math.min(h - 1, Math.floor(y / p) * p + (p >> 1))
        const d = Math.hypot(x - cx, y - cy) / (p / 2)
        const shade = d > 1 ? 0.55 : 1.1 - 0.35 * d * d
        rgb(j, (_v, c) => src[(cy * w + cx) * 4 + c]! * shade)
      })
      break
    }
    case 'artisticGlass': {
      const r = 3 * u
      eachPixel(w, h, (x, y, j) => {
        const xx = Math.min(w - 1, Math.max(0, x + Math.round((grain(x, y, 1) - 0.5) * 2 * r)))
        const yy = Math.min(h - 1, Math.max(0, y + Math.round((grain(x, y, 2) - 0.5) * 2 * r)))
        rgb(j, (_v, c) => src[(yy * w + xx) * 4 + c]!)
      })
      break
    }
    case 'artisticPlasticWrap': {
      const soft = greyOf(blur(src, w, h, 3 * u))
      eachPixel(w, h, (x, y, j) => {
        // light from the upper left over the softened relief
        const up = soft[Math.max(0, y - u) * w + Math.max(0, x - u)]!
        const shine = Math.max(0, soft[j]! - up) * 5 + (soft[j]! > 205 ? (soft[j]! - 205) * 1.5 : 0)
        rgb(j, (v) => v + shine)
      })
      break
    }
    case 'artisticCrisscrossEtching': {
      const g = greyOf(src)
      const p = 3 * u
      eachPixel(w, h, (x, y, j) => {
        const a = Math.floor((x + y) / u) % p === 0
        const b = Math.floor((x - y + 4096 * u) / u) % p === 0
        const l = g[j]!
        const ink = (l < 190 && a) || (l < 120 && b) || l < 50
        setGrey(px, j, ink ? 45 : 240)
      })
      break
    }
  }
}

/**
 * All of a picture's image effects on its pixels, in the order PowerPoint lists
 * them in the file: the artistic effect, then tone, then saturation.
 */
export function applyImageEffects(px: Px, w: number, h: number, fx: PictureImageEffects): void {
  if (fx.artistic) {
    const before = fx.artistic.trans ? new Uint8ClampedArray(px) : null
    artisticPixels(px, w, h, fx.artistic.name)
    if (before) {
      const t = Math.max(0, Math.min(1, fx.artistic.trans!))
      for (let i = 0; i < px.length; i += 4)
        for (let c = 0; c < 3; c++) px[i + c] = px[i + c]! * (1 - t) + before[i + c]! * t
    }
  }
  if (fx.colorTemp != null && fx.colorTemp !== 6500) temperaturePixels(px, fx.colorTemp)
  if (fx.saturation != null && fx.saturation !== 1) saturatePixels(px, fx.saturation)
}

/** the longest side an artistic effect is rendered at: its strokes are coarser than that */
const ARTISTIC_MAX_SIDE = 2560

type Source = HTMLImageElement | HTMLCanvasElement

/** `maxSide` scales the picture down first (thumbnails, the hover preview) */
export function renderImageEffects(
  source: Source,
  fx: PictureImageEffects,
  maxSide = fx.artistic ? ARTISTIC_MAX_SIDE : Infinity,
): HTMLCanvasElement {
  const sw = ('naturalWidth' in source ? source.naturalWidth : 0) || source.width || 1
  const sh = ('naturalHeight' in source ? source.naturalHeight : 0) || source.height || 1
  const k = Math.min(1, maxSide / Math.max(sw, sh))
  const canvas = document.createElement('canvas')
  canvas.width = Math.max(1, Math.round(sw * k))
  canvas.height = Math.max(1, Math.round(sh * k))
  const ctx = canvas.getContext('2d', { willReadFrequently: true })
  if (!ctx) return canvas
  ctx.drawImage(source, 0, 0, canvas.width, canvas.height)
  try {
    const data = ctx.getImageData(0, 0, canvas.width, canvas.height)
    applyImageEffects(data.data, canvas.width, canvas.height, fx)
    ctx.putImageData(data, 0, 0)
  } catch {
    /* a canvas the page may not read keeps the picture as it is */
  }
  return canvas
}

/** The rendered picture as a file: a JPEG stays a JPEG, anything else is a PNG (it may be see-through) */
export function encodeRendered(
  canvas: HTMLCanvasElement,
  sourceExt: string,
): {
  base64: string
  ext: string
} {
  const jpeg = /^jpe?g$/i.test(sourceExt)
  const url = jpeg ? canvas.toDataURL('image/jpeg', 0.92) : canvas.toDataURL('image/png')
  return { base64: url.slice(url.indexOf(',') + 1), ext: jpeg ? 'jpg' : 'png' }
}

export function loadImage(url: string): Promise<HTMLImageElement | null> {
  return new Promise((resolve) => {
    const img = new Image()
    img.onload = () => resolve(img)
    img.onerror = () => resolve(null)
    img.src = url
  })
}

const MIME: Record<string, string> = {
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  png: 'image/png',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
}
export const imageDataUrl = (base64: string, ext: string) =>
  `data:${MIME[ext.toLowerCase()] ?? 'image/png'};base64,${base64}`
