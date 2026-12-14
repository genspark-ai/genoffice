import type { PDFPageProxy } from 'pdfjs-dist'
import { AnnotationMode, OPS } from 'pdfjs-dist/legacy/build/pdf.mjs'

/**
 * A horizontal or vertical rule `[x1, y1, x2, y2]` in PDF user space (y up),
 * the space of the text items in search.ts. x1 ≤ x2 and y1 ≤ y2; a horizontal
 * rule has y1 === y2, a vertical one x1 === x2.
 */
export type PageRule = readonly [number, number, number, number]

/** Largest drift across a rule's length that still counts as straight */
const AXIS_TOLERANCE = 0.5
/** Shortest segment reported as a rule */
const MIN_RULE_LENGTH = 6
/** Thickest filled rectangle (or stroke) still read as a rule rather than a box */
const MAX_RULE_THICKNESS = 2.5

type Matrix = [number, number, number, number, number, number]

const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0]

/** m × n in PDF row-vector order: apply m first, then n */
const mul = (m: Matrix, n: Matrix): Matrix => [
  m[0] * n[0] + m[1] * n[2],
  m[0] * n[1] + m[1] * n[3],
  m[2] * n[0] + m[3] * n[2],
  m[2] * n[1] + m[3] * n[3],
  m[4] * n[0] + m[5] * n[2] + n[4],
  m[4] * n[1] + m[5] * n[3] + n[5],
]

const apply = (m: Matrix, x: number, y: number): [number, number] => [
  m[0] * x + m[2] * y + m[4],
  m[1] * x + m[3] * y + m[5],
]

/** pdf.js path-buffer opcodes (DrawOPS, not exported by the display build) */
const DRAW_MOVE = 0
const DRAW_LINE = 1
const DRAW_CURVE = 2
const DRAW_QUAD = 3
const DRAW_CLOSE = 4

const STROKE_OPS = new Set<number>([
  OPS.stroke,
  OPS.closeStroke,
  OPS.fillStroke,
  OPS.eoFillStroke,
  OPS.closeFillStroke,
  OPS.closeEOFillStroke,
])
const FILL_OPS = new Set<number>([
  OPS.fill,
  OPS.eoFill,
  OPS.fillStroke,
  OPS.eoFillStroke,
  OPS.closeFillStroke,
  OPS.closeEOFillStroke,
])

interface GState {
  ctm: Matrix
  lineWidth: number
}

/** One subpath: its points in user space and whether it contains a curve */
interface Subpath {
  pts: [number, number][]
  /** Straight segments as index pairs into pts (closePath adds last → first) */
  segs: [number, number][]
  curved: boolean
}

/** Splits a pdf.js path buffer into subpaths, mapping every point through ctm */
function readSubpaths(buf: ArrayLike<number>, ctm: Matrix): Subpath[] {
  const out: Subpath[] = []
  let cur: Subpath | null = null
  const begin = (start: [number, number]): Subpath => {
    const sp: Subpath = { pts: [start], segs: [], curved: false }
    out.push(sp)
    return sp
  }
  for (let k = 0; k < buf.length;) {
    const op = buf[k++]
    switch (op) {
      case DRAW_MOVE:
        cur = begin(apply(ctm, buf[k]!, buf[k + 1]!))
        k += 2
        break
      case DRAW_LINE: {
        cur ??= begin(apply(ctm, buf[k]!, buf[k + 1]!))
        cur.pts.push(apply(ctm, buf[k]!, buf[k + 1]!))
        cur.segs.push([cur.pts.length - 2, cur.pts.length - 1])
        k += 2
        break
      }
      case DRAW_CURVE:
      case DRAW_QUAD: {
        const n = op === DRAW_CURVE ? 6 : 4
        const ex = buf[k + n - 2]!
        const ey = buf[k + n - 1]!
        cur ??= begin(apply(ctm, ex, ey))
        cur.curved = true
        cur.pts.push(apply(ctm, ex, ey))
        k += n
        break
      }
      case DRAW_CLOSE:
        if (cur && cur.pts.length > 1) cur.segs.push([cur.pts.length - 1, 0])
        // A new segment after closePath starts from the subpath's first point
        if (cur) cur = begin(cur.pts[0]!)
        break
      default:
        // Unknown opcode: the rest of the buffer cannot be decoded safely
        return out
    }
  }
  return out
}

/** An axis-aligned segment of the required length, normalised; null otherwise */
function ruleOf(a: [number, number], b: [number, number]): PageRule | null {
  const dx = Math.abs(b[0] - a[0])
  const dy = Math.abs(b[1] - a[1])
  if (dy <= AXIS_TOLERANCE && dx >= MIN_RULE_LENGTH) {
    const y = (a[1] + b[1]) / 2
    return [Math.min(a[0], b[0]), y, Math.max(a[0], b[0]), y]
  }
  if (dx <= AXIS_TOLERANCE && dy >= MIN_RULE_LENGTH) {
    const x = (a[0] + b[0]) / 2
    return [x, Math.min(a[1], b[1]), x, Math.max(a[1], b[1])]
  }
  return null
}

/** The centre line of a filled subpath that is a thin axis-aligned rectangle */
function filledRule(sp: Subpath): PageRule | null {
  if (sp.curved || sp.pts.length < 4) return null
  let x0 = Infinity
  let y0 = Infinity
  let x1 = -Infinity
  let y1 = -Infinity
  for (const [x, y] of sp.pts) {
    x0 = Math.min(x0, x)
    y0 = Math.min(y0, y)
    x1 = Math.max(x1, x)
    y1 = Math.max(y1, y)
  }
  // Every vertex must sit on a bbox corner, and all four corners must be used
  const eps = 0.01
  const corners = new Set<number>()
  for (const [x, y] of sp.pts) {
    const cx = Math.abs(x - x0) <= eps ? 0 : Math.abs(x - x1) <= eps ? 1 : -1
    const cy = Math.abs(y - y0) <= eps ? 0 : Math.abs(y - y1) <= eps ? 2 : -1
    if (cx < 0 || cy < 0) return null
    corners.add(cx + cy)
  }
  if (corners.size !== 4) return null
  const w = x1 - x0
  const h = y1 - y0
  if (h <= MAX_RULE_THICKNESS && w >= MIN_RULE_LENGTH && h < w) {
    const y = (y0 + y1) / 2
    return [x0, y, x1, y]
  }
  if (w <= MAX_RULE_THICKNESS && h >= MIN_RULE_LENGTH && w < h) {
    const x = (x0 + x1) / 2
    return [x, y0, x, y1]
  }
  return null
}

/**
 * Horizontal and vertical rules drawn on a page — table row and column lines —
 * read from one pdf.js operator list (pdfjs-dist 6.x path format), no rendering.
 *
 * Reported: stroked straight segments (including the edges of stroked
 * rectangles) within 0.5 pt of horizontal or vertical and at least 6 pt long,
 * drawn with a line width of at most 2.5 pt; and filled axis-aligned
 * rectangles 2.5 pt thick or less and at least 6 pt long, as their centre line.
 * Coordinates go through the CTM (cm, q/Q, form XObject matrices) into PDF user
 * space. Curves, clip-only and unpainted paths, wide strokes and filled boxes
 * are ignored, as are annotation appearances.
 */
export async function extractPageRules(page: PDFPageProxy): Promise<PageRule[]> {
  const ops = await page.getOperatorList({ annotationMode: AnnotationMode.DISABLE })
  const rules: PageRule[] = []
  const seen = new Set<string>()
  const push = (r: PageRule | null): void => {
    if (!r || !Number.isFinite(r[0] + r[1] + r[2] + r[3])) return
    const key = r.map((v) => v.toFixed(2)).join(',')
    if (seen.has(key)) return
    seen.add(key)
    rules.push(r)
  }

  let gs: GState = { ctm: IDENTITY, lineWidth: 1 }
  const stack: GState[] = []
  const { fnArray, argsArray } = ops
  for (let i = 0; i < fnArray.length; i++) {
    const fn = fnArray[i]
    const args = argsArray[i] as unknown[]
    switch (fn) {
      case OPS.save:
        stack.push(gs)
        break
      case OPS.restore:
        gs = stack.pop() ?? gs
        break
      case OPS.transform:
        gs = { ...gs, ctm: mul(args as Matrix, gs.ctm) }
        break
      case OPS.setLineWidth:
        gs = { ...gs, lineWidth: Number(args[0]) || 0 }
        break
      case OPS.setGState:
        for (const [key, value] of (args[0] as [string, unknown][] | undefined) ?? []) {
          if (key === 'LW' && typeof value === 'number') gs = { ...gs, lineWidth: value }
        }
        break
      case OPS.paintFormXObjectBegin: {
        stack.push(gs)
        const m = args[0] as ArrayLike<number> | null | undefined
        if (m && m.length === 6) gs = { ...gs, ctm: mul(Array.from(m) as Matrix, gs.ctm) }
        break
      }
      case OPS.paintFormXObjectEnd:
        gs = stack.pop() ?? gs
        break
      case OPS.constructPath: {
        // pdf.js 5+/6: args = [paintOp, [Float32Array path buffer | null], minMax | null]
        const paint = args[0] as number
        const buf = (args[1] as (ArrayLike<number> | null)[] | undefined)?.[0]
        if (!buf) break
        const stroked = STROKE_OPS.has(paint)
        const filled = FILL_OPS.has(paint)
        if (!stroked && !filled) break // endPath: clipping or no-op
        const subpaths = readSubpaths(buf, gs.ctm)
        if (stroked) {
          // Device line width ≈ width × √|det CTM|; a wide stroke is a band, not a rule
          const m = gs.ctm
          const scale = Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2]))
          if (gs.lineWidth * scale <= MAX_RULE_THICKNESS) {
            for (const sp of subpaths) {
              for (const [a, b] of sp.segs) push(ruleOf(sp.pts[a]!, sp.pts[b]!))
            }
          }
        }
        if (filled) for (const sp of subpaths) push(filledRule(sp))
        break
      }
    }
  }
  return rules
}
