/**
 * DrawingML colours with their transforms, resolved as DrawingML states: lumMod/lumOff
 * and the other HSL transforms work in HSL space, tint/shade in linear light.
 */
import type { ThemeColors } from '../types'
import { attr, local, type FxEl } from './el'

/** straight-alpha sRGB, components 0..1 */
export interface Rgba {
  r: number
  g: number
  b: number
  a: number
}

const DEFAULT_SCHEME: Record<string, string> = {
  dk1: '000000',
  lt1: 'FFFFFF',
  dk2: '44546A',
  lt2: 'E7E6E6',
  accent1: '4472C4',
  accent2: 'ED7D31',
  accent3: 'A5A5A5',
  accent4: 'FFC000',
  accent5: '5B9BD5',
  accent6: '70AD47',
  hlink: '0563C1',
  folHlink: '954F72',
}

const SCHEME_ALIAS: Record<string, string> = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' }

export function hexRgba(hex: string, a = 1): Rgba {
  const v = parseInt(
    hex
      .replace(/[^0-9a-fA-F]/g, '')
      .padEnd(6, '0')
      .slice(0, 6),
    16,
  )
  return { r: ((v >> 16) & 255) / 255, g: ((v >> 8) & 255) / 255, b: (v & 255) / 255, a }
}

export function rgbaHex(c: Rgba): string {
  const h = (v: number) =>
    Math.round(clamp01(v) * 255)
      .toString(16)
      .padStart(2, '0')
      .toUpperCase()
  return h(c.r) + h(c.g) + h(c.b)
}

const clamp01 = (v: number): number => Math.max(0, Math.min(1, v))

const s2lin = (c: number): number => (c <= 0.04045 ? c / 12.92 : Math.pow((c + 0.055) / 1.055, 2.4))

function lin2s(c: number): number {
  if (c <= 0) return 0
  if (c >= 1) return 1
  return c <= 0.0031308 ? c * 12.92 : 1.055 * Math.pow(c, 1 / 2.4) - 0.055
}

function rgb2hsl(r: number, g: number, b: number): [number, number, number] {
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

function hsl2rgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) return [l, l, l]
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s
  const p = 2 * l - q
  let hk = (h % 360) / 360
  if (hk < 0) hk++
  const f = (t: number): number => {
    if (t < 0) t++
    if (t > 1) t--
    if (t < 1 / 6) return p + (q - p) * 6 * t
    if (t < 0.5) return q
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6
    return p
  }
  return [f(hk + 1 / 3), f(hk), f(hk - 1 / 3)]
}

/** an attribute in 1000ths of a percent ("50000") or as "50%" → percent */
function pct(v: string | undefined): number {
  if (!v) return 0
  if (v.endsWith('%')) return parseFloat(v) || 0
  return (parseFloat(v) || 0) / 1000
}

const PRESET_COLORS: Record<string, string> = {
  black: '000000',
  white: 'FFFFFF',
  red: 'FF0000',
  green: '008000',
  blue: '0000FF',
  yellow: 'FFFF00',
  cyan: '00FFFF',
  magenta: 'FF00FF',
  gray: '808080',
  grey: '808080',
  silver: 'C0C0C0',
  maroon: '800000',
  navy: '000080',
  olive: '808000',
  purple: '800080',
  teal: '008080',
  orange: 'FFA500',
  lime: '00FF00',
}

/** scheme slot colours, standard defaults where the theme has none */
export function schemeColors(theme?: ThemeColors | null): Record<string, string> {
  const out = { ...DEFAULT_SCHEME }
  if (theme) {
    for (const [k, v] of Object.entries(theme)) {
      if (typeof v === 'string' && /^[0-9A-Fa-f]{6}$/.test(v)) out[k] = v.toUpperCase()
    }
  }
  return out
}

function baseColor(e: FxEl, scheme: Record<string, string>): Rgba | null {
  switch (local(e)) {
    case 'srgbClr':
      return hexRgba(attr(e, 'val') ?? '000000')
    case 'sysClr': {
      const last = attr(e, 'lastClr')
      if (last) return hexRgba(last)
      return attr(e, 'val') === 'window' ? hexRgba('FFFFFF') : hexRgba('000000')
    }
    case 'scrgbClr':
      return {
        r: lin2s(pct(attr(e, 'r')) / 100),
        g: lin2s(pct(attr(e, 'g')) / 100),
        b: lin2s(pct(attr(e, 'b')) / 100),
        a: 1,
      }
    case 'hslClr': {
      const [r, g, b] = hsl2rgb(
        (parseFloat(attr(e, 'hue') ?? '0') || 0) / 60000,
        pct(attr(e, 'sat')) / 100,
        pct(attr(e, 'lum')) / 100,
      )
      return { r, g, b, a: 1 }
    }
    case 'prstClr':
      return hexRgba(PRESET_COLORS[(attr(e, 'val') ?? '').toLowerCase()] ?? '000000')
    case 'schemeClr': {
      let name = attr(e, 'val') ?? ''
      name = SCHEME_ALIAS[name] ?? name
      return hexRgba(scheme[name] ?? '000000')
    }
  }
  return null
}

function applyTransforms(c: Rgba, tr: FxEl[]): Rgba {
  let { r, g, b, a } = c
  for (const t of tr) {
    const raw = attr(t, 'val')
    const v = pct(raw) / 100
    const name = local(t)
    switch (name) {
      case 'alpha':
        a = clamp01(v)
        break
      case 'alphaMod':
        a = clamp01(a * v)
        break
      case 'alphaOff':
        a = clamp01(a + v)
        break
      case 'tint':
        r = lin2s(1 - (1 - s2lin(r)) * v)
        g = lin2s(1 - (1 - s2lin(g)) * v)
        b = lin2s(1 - (1 - s2lin(b)) * v)
        break
      case 'shade':
        r = lin2s(s2lin(r) * v)
        g = lin2s(s2lin(g) * v)
        b = lin2s(s2lin(b) * v)
        break
      case 'lumMod':
      case 'lumOff':
      case 'lum':
      case 'satMod':
      case 'satOff':
      case 'sat':
      case 'hueMod':
      case 'hueOff':
      case 'hue': {
        let [h, s, l] = rgb2hsl(r, g, b)
        if (name === 'lumMod') l *= v
        else if (name === 'lumOff') l += v
        else if (name === 'lum') l = v
        else if (name === 'satMod') s *= v
        else if (name === 'satOff') s += v
        else if (name === 'sat') s = v
        else if (name === 'hueMod') h *= v
        else if (name === 'hueOff') h += (parseFloat(raw ?? '0') || 0) / 60000
        else h = (parseFloat(raw ?? '0') || 0) / 60000
        ;[r, g, b] = hsl2rgb(h, clamp01(s), clamp01(l))
        break
      }
      case 'comp': {
        const [h, s, l] = rgb2hsl(r, g, b)
        ;[r, g, b] = hsl2rgb(h + 180, s, l)
        break
      }
      case 'inv':
        ;[r, g, b] = [1 - r, 1 - g, 1 - b]
        break
      case 'gray': {
        const y = 0.2126 * r + 0.7152 * g + 0.0722 * b
        ;[r, g, b] = [y, y, y]
        break
      }
      case 'gamma':
        ;[r, g, b] = [lin2s(r), lin2s(g), lin2s(b)]
        break
      case 'invGamma':
        ;[r, g, b] = [s2lin(r), s2lin(g), s2lin(b)]
        break
      case 'red':
        r = lin2s(v)
        break
      case 'green':
        g = lin2s(v)
        break
      case 'blue':
        b = lin2s(v)
        break
      case 'redMod':
        r = lin2s(s2lin(r) * v)
        break
      case 'greenMod':
        g = lin2s(s2lin(g) * v)
        break
      case 'blueMod':
        b = lin2s(s2lin(b) * v)
        break
      case 'redOff':
        r = lin2s(s2lin(r) + v)
        break
      case 'greenOff':
        g = lin2s(s2lin(g) + v)
        break
      case 'blueOff':
        b = lin2s(s2lin(b) + v)
        break
    }
    r = clamp01(r)
    g = clamp01(g)
    b = clamp01(b)
  }
  return { r, g, b, a }
}

/** a colour choice element (srgbClr, schemeClr…) with its transforms */
export function parseColor(
  e: FxEl | null | undefined,
  scheme: Record<string, string>,
): Rgba | null {
  if (!e) return null
  const c = baseColor(e, scheme)
  return c ? applyTransforms(c, e.c) : null
}

/** the first colour child of a fill-like element (solidFill, outerShdw, glow…) */
export function firstColor(
  e: FxEl | null | undefined,
  scheme: Record<string, string>,
): Rgba | null {
  if (!e) return null
  for (const k of e.c) {
    const c = parseColor(k, scheme)
    if (c) return c
  }
  return null
}
