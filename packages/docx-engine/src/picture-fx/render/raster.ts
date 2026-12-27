/**
 * Exact-area anti-aliased polygon rasterizing and the preset geometries
 * pictures are cropped to.
 */
import { clamp, Mask } from './img'

export interface Pt {
  x: number
  y: number
}

/** closed polygons */
export type Path = Pt[][]

/** coverage of a path (non-zero, closed sub-paths) on a w × h mask */
export function rasterize(p: Path, w: number, h: number): Mask {
  const acc = new Float32Array(w * h + 1)
  for (const poly of p) {
    const n = poly.length
    for (let i = 0; i < n; i++) drawLine(acc, w, h, poly[i]!, poly[(i + 1) % n]!)
  }
  const m = new Mask(w, h)
  for (let y = 0; y < h; y++) {
    let s = 0
    for (let x = 0; x < w; x++) {
      s += acc[y * w + x]!
      const v = Math.abs(s)
      m.v[y * w + x] = v > 1 ? 1 : v
    }
  }
  return m
}

function put(acc: Float32Array, line: number, x: number, w: number, v: number): void {
  if (x < 0) x = 0
  if (x >= w) return
  acc[line + x]! += v
}

function drawLine(acc: Float32Array, w: number, h: number, p0: Pt, p1: Pt): void {
  if (p0.y === p1.y) return
  let dir = 1
  if (p0.y > p1.y) {
    dir = -1
    ;[p0, p1] = [p1, p0]
  }
  const dxdy = (p1.x - p0.x) / (p1.y - p0.y)
  let x = p0.x
  let y0 = p0.y
  if (y0 < 0) {
    x -= y0 * dxdy
    y0 = 0
  }
  const yEnd = Math.min(p1.y, h)
  for (let y = Math.floor(y0); y < yEnd; y++) {
    if (y < 0 || y >= h) continue
    const line = y * w
    const dy = Math.min(y + 1, yEnd) - Math.max(y, y0)
    const xnext = x + dxdy * dy
    const d = dy * dir
    const x0 = Math.min(x, xnext)
    const x1 = Math.max(x, xnext)
    if (x1 < 0) {
      acc[line]! += d
      x = xnext
      continue
    }
    const x0f = Math.floor(x0)
    const x0i = x0f
    const x1c = Math.ceil(x1)
    const x1i = x1c
    if (x1i <= x0i + 1) {
      const xmf = 0.5 * (x + xnext) - x0f
      put(acc, line, x0i, w, d * (1 - xmf))
      put(acc, line, x0i + 1, w, d * xmf)
    } else {
      const s = 1 / (x1 - x0)
      const x0d = x0 - x0f
      const a0 = 0.5 * s * (1 - x0d) * (1 - x0d)
      const x1d = x1 - x1c + 1
      const am = 0.5 * s * x1d * x1d
      put(acc, line, x0i, w, d * a0)
      if (x1i === x0i + 2) {
        put(acc, line, x0i + 1, w, d * (1 - a0 - am))
      } else {
        const a1 = s * (1.5 - x0d)
        put(acc, line, x0i + 1, w, d * (a1 - a0))
        for (let xi = x0i + 2; xi < x1i - 1; xi++) put(acc, line, xi, w, d * s)
        const a2 = a1 + (x1i - x0i - 3) * s
        put(acc, line, x1i - 1, w, d * (1 - a2 - am))
      }
      put(acc, line, x1i, w, d * am)
    }
    x = xnext
  }
}

function arc(
  cx: number,
  cy: number,
  rx: number,
  ry: number,
  a0: number,
  a1: number,
  out: Pt[] = [],
): Pt[] {
  const n = Math.max(2, Math.ceil(Math.abs(a1 - a0) / (Math.PI / 64)))
  for (let i = 0; i <= n; i++) {
    const a = a0 + ((a1 - a0) * i) / n
    out.push({ x: cx + rx * Math.cos(a), y: cy + ry * Math.sin(a) })
  }
  return out
}

function roundedRect(
  x: number,
  y: number,
  w: number,
  h: number,
  tl: number,
  tr: number,
  br: number,
  bl: number,
): Pt[] {
  const p: Pt[] = []
  if (tl > 0) arc(x + tl, y + tl, tl, tl, Math.PI, 1.5 * Math.PI, p)
  else p.push({ x, y })
  if (tr > 0) arc(x + w - tr, y + tr, tr, tr, 1.5 * Math.PI, 2 * Math.PI, p)
  else p.push({ x: x + w, y })
  if (br > 0) arc(x + w - br, y + h - br, br, br, 0, 0.5 * Math.PI, p)
  else p.push({ x: x + w, y: y + h })
  if (bl > 0) arc(x + bl, y + h - bl, bl, bl, 0.5 * Math.PI, Math.PI, p)
  else p.push({ x, y: y + h })
  return p
}

const P = (x: number, y: number): Pt => ({ x, y })

/** outline of a preset geometry in the box (x, y, w, h); adj values in 1/100000 */
export function geometry(
  prst: string,
  x: number,
  y: number,
  w: number,
  h: number,
  adj: Record<string, number> = {},
): Path {
  const ss = Math.min(w, h)
  const get = (k: string, def: number) => adj[k] ?? def
  const r50 = (k: string, def: number) => (ss * clamp(get(k, def), 0, 50000)) / 100000
  let pts: Pt[]
  switch (prst) {
    case 'ellipse':
      pts = arc(x + w / 2, y + h / 2, w / 2, h / 2, 0, 2 * Math.PI)
      break
    case 'roundRect': {
      const r = r50('adj', 16667)
      pts = roundedRect(x, y, w, h, r, r, r, r)
      break
    }
    case 'round2DiagRect': {
      const r1 = r50('adj1', 16667)
      const r2 = r50('adj2', 0)
      pts = roundedRect(x, y, w, h, r1, r2, r1, r2)
      break
    }
    case 'round2SameRect': {
      const r1 = r50('adj1', 16667)
      const r2 = r50('adj2', 0)
      pts = roundedRect(x, y, w, h, r1, r1, r2, r2)
      break
    }
    case 'round1Rect': {
      const r = r50('adj', 16667)
      pts = roundedRect(x, y, w, h, 0, r, 0, 0)
      break
    }
    case 'snip1Rect': {
      const r = r50('adj', 16667)
      pts = [P(x, y), P(x + w - r, y), P(x + w, y + r), P(x + w, y + h), P(x, y + h)]
      break
    }
    case 'snip2DiagRect': {
      const r1 = r50('adj1', 0)
      const r2 = r50('adj2', 16667)
      pts = [
        P(x + r1, y),
        P(x + w - r2, y),
        P(x + w, y + r2),
        P(x + w, y + h - r1),
        P(x + w - r1, y + h),
        P(x + r2, y + h),
        P(x, y + h - r2),
        P(x, y + r1),
      ]
      break
    }
    case 'snip2SameRect': {
      const r1 = r50('adj1', 16667)
      const r2 = r50('adj2', 0)
      pts = [
        P(x + r1, y),
        P(x + w - r1, y),
        P(x + w, y + r1),
        P(x + w, y + h - r2),
        P(x + w - r2, y + h),
        P(x + r2, y + h),
        P(x, y + h - r2),
        P(x, y + r1),
      ]
      break
    }
    case 'snipRoundRect': {
      const r1 = r50('adj1', 16667)
      const r2 = r50('adj2', 16667)
      pts = arc(x + r1, y + r1, r1, r1, Math.PI, 1.5 * Math.PI)
      pts.push(P(x + w - r2, y), P(x + w, y + r2), P(x + w, y + h), P(x, y + h))
      break
    }
    case 'hexagon': {
      const a = r50('adj', 25000)
      pts = [
        P(x + a, y),
        P(x + w - a, y),
        P(x + w, y + h / 2),
        P(x + w - a, y + h),
        P(x + a, y + h),
        P(x, y + h / 2),
      ]
      break
    }
    case 'octagon': {
      const a = r50('adj', 29289)
      pts = [
        P(x + a, y),
        P(x + w - a, y),
        P(x + w, y + a),
        P(x + w, y + h - a),
        P(x + w - a, y + h),
        P(x + a, y + h),
        P(x, y + h - a),
        P(x, y + a),
      ]
      break
    }
    case 'triangle': {
      const a = clamp(get('adj', 50000), 0, 100000) / 100000
      pts = [P(x + w * a, y), P(x + w, y + h), P(x, y + h)]
      break
    }
    case 'diamond':
      pts = [P(x + w / 2, y), P(x + w, y + h / 2), P(x + w / 2, y + h), P(x, y + h / 2)]
      break
    case 'parallelogram': {
      const a = (ss * clamp(get('adj', 25000), 0, (100000 * w) / ss)) / 100000
      pts = [P(x + a, y), P(x + w, y), P(x + w - a, y + h), P(x, y + h)]
      break
    }
    case 'trapezoid': {
      const a = (ss * clamp(get('adj', 25000), 0, (50000 * w) / ss)) / 100000
      pts = [P(x + a, y), P(x + w - a, y), P(x + w, y + h), P(x, y + h)]
      break
    }
    case 'pentagon':
    case 'homePlate': {
      const a = (ss * clamp(get('adj', 50000), 0, 100000)) / 100000
      pts = [P(x, y), P(x + w - a, y), P(x + w, y + h / 2), P(x + w - a, y + h), P(x, y + h)]
      break
    }
    case 'plaque': {
      const r = r50('adj', 16667)
      pts = [P(x + r, y), P(x + w - r, y)]
      arc(x + w, y, r, r, Math.PI, 0.5 * Math.PI, pts)
      arc(x + w, y + h, r, r, 1.5 * Math.PI, Math.PI, pts)
      arc(x, y + h, r, r, 0, -0.5 * Math.PI, pts)
      arc(x, y, r, r, 0.5 * Math.PI, 0, pts)
      break
    }
    default:
      pts = [P(x, y), P(x + w, y), P(x + w, y + h), P(x, y + h)]
  }
  return [pts]
}

export const transformPath = (p: Path, f: (pt: Pt) => Pt): Path => p.map((poly) => poly.map(f))
