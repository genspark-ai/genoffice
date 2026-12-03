import type { CustGeomPathCmd } from '@genoffice/pptx-engine'

const ARG_COUNT: Record<string, number> = {
  M: 2,
  L: 2,
  H: 1,
  V: 1,
  C: 6,
  S: 4,
  Q: 4,
  T: 2,
  A: 7,
  Z: 0,
}
const NUMBER = /[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/y
const MAX_CMDS = 4000

/** Endpoint-parameterized SVG arc as cubic segments of at most a quarter turn; each entry is [c1x, c1y, c2x, c2y, x, y]. */
function arcToCubics(
  x1: number,
  y1: number,
  rxIn: number,
  ryIn: number,
  phiDeg: number,
  largeArc: boolean,
  sweep: boolean,
  x2: number,
  y2: number,
): number[][] {
  let rx = Math.abs(rxIn)
  let ry = Math.abs(ryIn)
  if (!rx || !ry || (x1 === x2 && y1 === y2)) return []
  const phi = (phiDeg * Math.PI) / 180
  const cos = Math.cos(phi)
  const sin = Math.sin(phi)
  const dx = (x1 - x2) / 2
  const dy = (y1 - y2) / 2
  const x1p = cos * dx + sin * dy
  const y1p = -sin * dx + cos * dy
  const lambda = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry)
  if (lambda > 1) {
    rx *= Math.sqrt(lambda)
    ry *= Math.sqrt(lambda)
  }
  const den = rx * rx * y1p * y1p + ry * ry * x1p * x1p
  const co =
    (largeArc === sweep ? -1 : 1) *
    Math.sqrt(Math.max(0, den ? (rx * rx * ry * ry - den) / den : 0))
  const cxp = (co * rx * y1p) / ry
  const cyp = (-co * ry * x1p) / rx
  const cx = cos * cxp - sin * cyp + (x1 + x2) / 2
  const cy = sin * cxp + cos * cyp + (y1 + y2) / 2
  const start = Math.atan2((y1p - cyp) / ry, (x1p - cxp) / rx)
  let sweepAngle = Math.atan2((-y1p - cyp) / ry, (-x1p - cxp) / rx) - start
  if (!sweep && sweepAngle > 0) sweepAngle -= 2 * Math.PI
  else if (sweep && sweepAngle < 0) sweepAngle += 2 * Math.PI
  const segments = Math.max(1, Math.ceil(Math.abs(sweepAngle) / (Math.PI / 2) - 1e-9))
  const delta = sweepAngle / segments
  const t = (4 / 3) * Math.tan(delta / 4)
  const at = (u: number, v: number): [number, number] => [
    cx + rx * u * cos - ry * v * sin,
    cy + rx * u * sin + ry * v * cos,
  ]
  const out: number[][] = []
  for (let k = 0; k < segments; k++) {
    const a1 = start + k * delta
    const a2 = a1 + delta
    out.push([
      ...at(Math.cos(a1) - t * Math.sin(a1), Math.sin(a1) + t * Math.cos(a1)),
      ...at(Math.cos(a2) + t * Math.sin(a2), Math.sin(a2) - t * Math.cos(a2)),
      ...(k === segments - 1 ? [x2, y2] : at(Math.cos(a2), Math.sin(a2))),
    ])
  }
  return out
}

/**
 * SVG path data as absolute M/L/C/Q/Z commands in the path's own units, or
 * null when it does not parse. Relative commands, H/V, smooth curves and arcs
 * are resolved; arcs become cubics.
 */
export function svgPathToCmds(d: string): CustGeomPathCmd[] | null {
  const out: CustGeomPathCmd[] = []
  let i = 0
  const skip = (): void => {
    while (i < d.length && /[\s,]/.test(d[i]!)) i++
  }
  const number = (): number | null => {
    skip()
    NUMBER.lastIndex = i
    const m = NUMBER.exec(d)
    if (!m) return null
    i = NUMBER.lastIndex
    return Number(m[0])
  }
  // Minified paths run the two arc flags into the next number ("a1 1 0 01.5.5").
  const flag = (): number | null => {
    skip()
    const c = d[i]
    if (c !== '0' && c !== '1') return null
    i++
    return Number(c)
  }
  let x = 0
  let y = 0
  let startX = 0
  let startY = 0
  let cubicCtl: [number, number] | null = null
  let quadCtl: [number, number] | null = null
  let cmd = ''
  for (;;) {
    skip()
    if (i >= d.length) break
    if (/[a-zA-Z]/.test(d[i]!)) {
      cmd = d[i]!
      i++
      if (!(cmd.toUpperCase() in ARG_COUNT)) return null
    } else if (!cmd || cmd.toUpperCase() === 'Z') return null
    const op = cmd.toUpperCase()
    const rel = cmd !== op
    const args: number[] = []
    for (let k = 0; k < ARG_COUNT[op]!; k++) {
      const v = op === 'A' && (k === 3 || k === 4) ? flag() : number()
      if (v === null) return null
      args.push(v)
    }
    if (out.length === 0 && op !== 'M') return null
    const ax = (v: number) => (rel ? x + v : v)
    const ay = (v: number) => (rel ? y + v : v)
    let nextCubic: [number, number] | null = null
    let nextQuad: [number, number] | null = null
    if (op === 'M') {
      x = startX = ax(args[0]!)
      y = startY = ay(args[1]!)
      out.push({ op: 'M', pts: [x, y] })
      cmd = rel ? 'l' : 'L'
    } else if (op === 'L' || op === 'H' || op === 'V') {
      const nx = op === 'V' ? x : ax(args[0]!)
      const ny = op === 'H' ? y : ay(args[op === 'V' ? 0 : 1]!)
      out.push({ op: 'L', pts: [(x = nx), (y = ny)] })
    } else if (op === 'C' || op === 'S') {
      const c1: [number, number] =
        op === 'C'
          ? [ax(args[0]!), ay(args[1]!)]
          : cubicCtl
            ? [2 * x - cubicCtl[0], 2 * y - cubicCtl[1]]
            : [x, y]
      const o = op === 'C' ? 2 : 0
      const c2: [number, number] = [ax(args[o]!), ay(args[o + 1]!)]
      const nx = ax(args[o + 2]!)
      const ny = ay(args[o + 3]!)
      out.push({ op: 'C', pts: [...c1, ...c2, nx, ny] })
      nextCubic = c2
      x = nx
      y = ny
    } else if (op === 'Q' || op === 'T') {
      const c: [number, number] =
        op === 'Q'
          ? [ax(args[0]!), ay(args[1]!)]
          : quadCtl
            ? [2 * x - quadCtl[0], 2 * y - quadCtl[1]]
            : [x, y]
      const o = op === 'Q' ? 2 : 0
      const nx = ax(args[o]!)
      const ny = ay(args[o + 1]!)
      out.push({ op: 'Q', pts: [...c, nx, ny] })
      nextQuad = c
      x = nx
      y = ny
    } else if (op === 'A') {
      const nx = ax(args[5]!)
      const ny = ay(args[6]!)
      const cubics = arcToCubics(x, y, args[0]!, args[1]!, args[2]!, !!args[3], !!args[4], nx, ny)
      if (cubics.length === 0) out.push({ op: 'L', pts: [nx, ny] })
      for (const pts of cubics) out.push({ op: 'C', pts })
      x = nx
      y = ny
    } else {
      out.push({ op: 'Z', pts: [] })
      x = startX
      y = startY
    }
    cubicCtl = nextCubic
    quadCtl = nextQuad
    if (out.length > MAX_CMDS) return null
  }
  return out.length > 1 ? out : null
}

/** Bounding box of every point a path names (control points included). */
export function pathBounds(cmds: CustGeomPathCmd[]): {
  x: number
  y: number
  w: number
  h: number
} {
  let minX = Infinity
  let minY = Infinity
  let maxX = -Infinity
  let maxY = -Infinity
  for (const c of cmds) {
    for (let k = 0; k < c.pts.length; k += 2) {
      minX = Math.min(minX, c.pts[k]!)
      maxX = Math.max(maxX, c.pts[k]!)
      minY = Math.min(minY, c.pts[k + 1]!)
      maxY = Math.max(maxY, c.pts[k + 1]!)
    }
  }
  return { x: minX, y: minY, w: maxX - minX, h: maxY - minY }
}
