/**
 * WordArt preset text warp (<a:bodyPr><a:prstTxWarp>): bend the laid-out glyphs along
 * the preset's envelope, per character.
 *
 * Model (an approximation of PowerPoint's glyph-outline warping):
 *   1. The text block scales to fill the shape's text area (WordArt bodies stretch
 *      their text to the frame; the plain layout is much smaller than the reference).
 *   2. Each character maps by its normalized center u ∈ [0,1] across the block:
 *      - baseline presets (waves, curves, cans) move the character along a curve,
 *        curves also rotate it to the tangent;
 *      - envelope presets (inflate/triangle) squeeze it vertically between a top(u)
 *        and bottom(u) curve via scaleY;
 *      - band presets (square, fades, rings, arches, circle, button, pours) follow the preset's
 *        own paths: a character is sheared between a top and a bottom edge, or rides a
 *        single path at its own size.
 *   Whole-glyph transforms only — glyph outlines are not themselves bent, which reads
 *   correctly at slide sizes and degrades gracefully.
 *
 * Every glyph is emitted center-anchored: position = the character center, offset =
 * half the local box, so rotation and scaling spin around the center.
 *
 * Unsupported presets return null and the caller keeps the straight layout.
 */
import { inPlaneRotationDeg, planeAffine, type ShapeRenderNode } from '@genoffice/pptx-render'
import type { GlyphDraw } from './konva-adapter'

/** Canvas measurer on the same font stack Konva draws with (module-level cached ctx). */
let mctx: CanvasRenderingContext2D | null = null
export function measureGlyph(text: string, g: GlyphDraw): number {
  mctx ??= document.createElement('canvas').getContext('2d')
  if (!mctx) return text.length * g.fontSize * 0.6
  mctx.fontKerning = 'normal'
  mctx.font = `${g.fontStyle && g.fontStyle !== 'normal' ? g.fontStyle + ' ' : ''}${g.fontSize}px ${g.fontFamily}`
  return mctx.measureText(text).width
}

interface WarpSpec {
  /** Character-center y offset at u (px, + = down); amplitude a is already in px */
  baseline?: (u: number, a: number) => number
  /** Rotate baseline characters to the curve tangent (arches; waves stay upright) */
  tangent?: boolean
  /** Vertical envelope at u in box units: [top, bottom], 0 = box top, 1 = box bottom */
  envelope?: (u: number) => [number, number]
  /** The preset's paths in box px, one band per line of text (a1/a2 as the file has them) */
  bands?: (w: number, h: number, a1: number, a2: number) => Band[]
  /** Default primary adjust (1/100000 of the box height; 1/60000 degree for arcs) */
  defAdj: number
  defAdj2?: number
}

type Pt = readonly [number, number]
type Curve = (u: number) => Pt
/** Text stretches between `top` and `bottom`; without `bottom` it rides `top` at its own size */
interface Band {
  top: Curve
  bottom?: Curve
}

const pin = (lo: number, v: number, hi: number) => Math.min(Math.max(v, lo), hi)
const seg =
  (x0: number, y0: number, x1: number, y1: number): Curve =>
  (u) => [x0 + (x1 - x0) * u, y0 + (y1 - y0) * u]

/** Elliptical arc from `st` sweeping `sw` degrees (clockwise on screen) */
function arc(cx: number, cy: number, rx: number, ry: number, st: number, sw: number): Curve {
  // OOXML gives the angle as seen; the ellipse is walked by its parametric angle
  const par = (deg: number) => {
    const t = (deg * Math.PI) / 180
    return t + Math.atan2(rx * Math.sin(t), ry * Math.cos(t)) - Math.atan2(Math.sin(t), Math.cos(t))
  }
  const t0 = par(st)
  const t1 = par(st + sw)
  return (u) => {
    const t = t0 + (t1 - t0) * u
    return [cx + rx * Math.cos(t), cy + ry * Math.sin(t)]
  }
}

// Start and sweep of the preset arcs, transcribed from presetTextWarpDefinitions (degrees)
const archAngle = (adj: number) => pin(0, adj / 60000, 359.99)
function archUp(a: number): [number, number] {
  const v1 = 180 - a
  const d1 = (v1 > 0 ? v1 : 540 - a) - a
  return [a, 90 - a > 0 ? d1 : v1 > 0 ? d1 + 360 : 270 - a > 0 ? d1 : d1 + 360]
}
function archDown(a: number): [number, number] {
  const v1 = 180 - a
  const st = v1 < 0 ? 540 - a : v1
  const d1 = a - st
  if (st <= 0) return [st, -180]
  return [st, 90 - a > 0 ? d1 : v1 > 0 ? d1 - 360 : 270 - a > 0 ? d1 : d1 - 360]
}
const circleSweep = (a: number) => (a < 180 ? 360 - 2 * a : a > 180 ? 720 - 2 * a : 360)
function button(a: number): [stT: number, swT: number, stB: number, swB: number] {
  const bot = 90 - a
  const lef = 180 - a
  const top = 270 - a
  const st = a > 0 ? (bot > 0 ? 360 - a : lef > 0 ? 180 : top > 0 ? a : 0) : 0
  const stB = st > 0 ? 360 - st : 0
  const v1 = a > 0 ? (bot > 0 ? 2 * bot : lef > 0 ? 180 : top > 0 ? -2 * top : -180) : 180
  return lef > 0 ? [stB, v1, st, -v1] : [st, -v1, stB, v1]
}

function fadeBands(up: boolean): WarpSpec['bands'] {
  return (w, h, a1) => {
    const dx = (pin(0, a1, 49999) / 100000) * w
    const narrow = seg(dx, up ? 0 : h, w - dx, up ? 0 : h)
    const wide = seg(0, up ? h : 0, w, up ? h : 0)
    return [up ? { top: narrow, bottom: wide } : { top: wide, bottom: narrow }]
  }
}
function ringBands(dir: 1 | -1): WarpSpec['bands'] {
  return (w, h, a1) => {
    const r = ((pin(50000, a1, 99000) / 100000) * h) / 2
    return [
      {
        top: arc(w / 2, r, w / 2, r, 180, 360 * dir),
        bottom: arc(w / 2, h - r, w / 2, r, 180, 360 * dir),
      },
    ]
  }
}
/** Outer and inner ellipse of a pour preset, as arc factories */
function pourArcs(w: number, h: number, a2: number, min = 0) {
  const k = pin(min, a2, 99000) / 100000
  return {
    k,
    outer: (st: number, sw: number) => arc(w / 2, h / 2, w / 2, h / 2, st, sw),
    inner: (st: number, sw: number) => arc(w / 2, h / 2, (w / 2) * k, (h / 2) * k, st, sw),
  }
}

const bump = (u: number) => 4 * u * (1 - u) // 0 at the edges, 1 mid-box
const vee = (u: number) => Math.abs(2 * u - 1) // 1 at the edges, 0 mid-box

const WARPS: Record<string, WarpSpec> = {
  // Waves: the line undulates, glyphs stay upright (PowerPoint reference)
  textWave1: { baseline: (u, a) => 1.5 * a * Math.sin(2 * Math.PI * u), defAdj: 12500 },
  textWave2: { baseline: (u, a) => -1.5 * a * Math.sin(2 * Math.PI * u), defAdj: 12500 },
  textDoubleWave1: { baseline: (u, a) => 1.5 * a * Math.sin(4 * Math.PI * u), defAdj: 6250 },
  textWave4: { baseline: (u, a) => -1.5 * a * Math.sin(4 * Math.PI * u), defAdj: 6250 },
  // Curves: glyphs follow the curve tangent
  textCurveUp: { baseline: (u, a) => -a * bump(u), tangent: true, defAdj: 45977 },
  textCurveDown: { baseline: (u, a) => a * bump(u), tangent: true, defAdj: 45977 },
  // Cans: both edges bow the same way; characters shift, height stays
  textCanUp: { baseline: (u, a) => -a * bump(u), defAdj: 18750 },
  textCanDown: { baseline: (u, a) => a * bump(u), defAdj: 18750 },
  // Envelope presets: characters stretch between the curves
  textInflate: { envelope: (u) => [0.2 - 0.2 * bump(u), 0.8 + 0.2 * bump(u)], defAdj: 12500 },
  textDeflate: { envelope: (u) => [0.28 * bump(u), 1 - 0.28 * bump(u)], defAdj: 12500 },
  textInflateTop: { envelope: (u) => [0.4 - 0.4 * bump(u), 1], defAdj: 12500 },
  textInflateBottom: { envelope: (u) => [0, 0.6 + 0.4 * bump(u)], defAdj: 12500 },
  textDeflateTop: { envelope: (u) => [0.45 * bump(u), 1], defAdj: 12500 },
  textDeflateBottom: { envelope: (u) => [0, 1 - 0.45 * bump(u)], defAdj: 12500 },
  textDeflateInflate: {
    envelope: (u) => {
      const h = 0.3 + 0.7 * vee(u) // pinched mid-box, full height at the edges
      return [0.5 - h / 2, 0.5 + h / 2]
    },
    defAdj: 12500,
  },
  // Triangles: one flat edge, the other a V/Λ
  textTriangle: { envelope: (u) => [0.6 - 0.6 * vee(u), 1], defAdj: 50000 },
  textTriangleInverted: { envelope: (u) => [0, 0.4 + 0.6 * vee(u)], defAdj: 50000 },
  // Stop: full height through the middle half, tapering to half height at both ends
  textStop: {
    envelope: (u) => {
      const e = Math.max(0, 1 - Math.min(u, 1 - u) / 0.25) * 0.25
      return [e, 1 - e]
    },
    defAdj: 25000,
  },
  // Chevrons: both edges make the same V; characters shift, height stays
  textChevron: { baseline: (u, a) => a * (vee(u) - 0.5), defAdj: 25000 },
  textChevronInverted: { baseline: (u, a) => -a * (vee(u) - 0.5), defAdj: 25000 },
  textDeflateInflateDeflate: {
    envelope: (u) => {
      const h = 0.7 + 0.3 * Math.cos(4 * Math.PI * u) // pinched at the quarters
      return [0.5 - h / 2, 0.5 + h / 2]
    },
    defAdj: 12500,
  },
  // Fades: the line narrows toward one end, centered
  textFadeRight: { envelope: (u) => [0.33 * u, 1 - 0.33 * u], defAdj: 33333 },
  textFadeLeft: { envelope: (u) => [0.33 * (1 - u), 1 - 0.33 * (1 - u)], defAdj: 33333 },
  // Slants: the whole line climbs or falls, glyphs upright
  textSlantUp: { baseline: (u, a) => (0.5 - u) * a, defAdj: 45000 },
  textSlantDown: { baseline: (u, a) => (u - 0.5) * a, defAdj: 45000 },
  // Cascades: one edge flat, the other running diagonally
  textCascadeUp: { envelope: (u) => [0, 1 - 0.55 * u], defAdj: 44444 },
  textCascadeDown: { envelope: (u) => [0, 0.45 + 0.55 * u], defAdj: 44444 },
  textPlain: {
    bands: (w, h, a1) => {
      const mid = (pin(30000, a1, 70000) / 100000) * w
      const dx = mid > w / 2 ? 2 * (w - mid) : 2 * mid
      return mid > w / 2
        ? [{ top: seg(0, 0, dx, 0), bottom: seg(w - dx, h, w, h) }]
        : [{ top: seg(w - dx, 0, w, 0), bottom: seg(0, h, dx, h) }]
    },
    defAdj: 50000,
  },
  textFadeUp: { bands: fadeBands(true), defAdj: 33333 },
  textFadeDown: { bands: fadeBands(false), defAdj: 33333 },
  // Rings: once around a band seen at an angle, so the far half reads mirrored
  textRingInside: { bands: ringBands(1), defAdj: 60000 },
  textRingOutside: { bands: ringBands(-1), defAdj: 60000 },
  textCircle: {
    bands: (w, h, a1) => {
      const a = archAngle(a1)
      return [{ top: arc(w / 2, h / 2, w / 2, h / 2, a, circleSweep(a)) }]
    },
    defAdj: 10800000,
  },
  textArchUp: {
    bands: (w, h, a1) => [{ top: arc(w / 2, h / 2, w / 2, h / 2, ...archUp(archAngle(a1))) }],
    defAdj: 10800000,
  },
  textArchDown: {
    bands: (w, h, a1) => [{ top: arc(w / 2, h / 2, w / 2, h / 2, ...archDown(archAngle(a1))) }],
    defAdj: 0,
  },
  textButton: {
    bands: (w, h, a1) => {
      const [stT, swT, stB, swB] = button(archAngle(a1))
      return [
        { top: arc(w / 2, h / 2, w / 2, h / 2, stT, swT) },
        { top: seg(0, h / 2, w, h / 2) },
        { top: arc(w / 2, h / 2, w / 2, h / 2, stB, swB) },
      ]
    },
    defAdj: 10800000,
  },
  textArchUpPour: {
    bands: (w, h, a1, a2) => {
      const { outer, inner } = pourArcs(w, h, a2)
      const [st, sw] = archUp(archAngle(a1))
      return [{ top: outer(st, sw), bottom: inner(st, sw) }]
    },
    defAdj: 10800000,
    defAdj2: 50000,
  },
  textArchDownPour: {
    bands: (w, h, a1, a2) => {
      const { outer, inner } = pourArcs(w, h, a2)
      const [st, sw] = archDown(archAngle(a1))
      return [{ top: inner(st, sw), bottom: outer(st, sw) }]
    },
    defAdj: 0,
    defAdj2: 25000,
  },
  textCirclePour: {
    bands: (w, h, a1, a2) => {
      const { outer, inner } = pourArcs(w, h, a2)
      const a = archAngle(a1)
      return [{ top: outer(a, circleSweep(a)), bottom: inner(a, circleSweep(a)) }]
    },
    defAdj: 10800000,
    defAdj2: 50000,
  },
  textButtonPour: {
    bands: (w, h, a1, a2) => {
      const { k, outer, inner } = pourArcs(w, h, a2, 40000)
      const [stT, swT, stB, swB] = button(archAngle(a1))
      // the middle line sits in the inner ellipse, as tall as the two arc bands
      const d = (h / 2) * (1 - k) * 0.5
      const half = (w / 2) * k * Math.sqrt(Math.max(1 - (d * d) / ((h / 2) * k) ** 2, 0))
      return [
        { top: outer(stT, swT), bottom: inner(stT, swT) },
        {
          top: seg(w / 2 - half, h / 2 - d, w / 2 + half, h / 2 - d),
          bottom: seg(w / 2 - half, h / 2 + d, w / 2 + half, h / 2 + d),
        },
        { top: inner(stB, swB), bottom: outer(stB, swB) },
      ]
    },
    defAdj: 10800000,
    defAdj2: 50000,
  },
}

/** Whether warpGlyphs draws this preset (the others keep the straight layout) */
export const drawsWarp = (prst: string): boolean => prst in WARPS

/**
 * Split the runs into per-character glyphs, repacked contiguously by canvas-measured
 * widths, grouped into lines by their layout line (runs of different sizes on one line
 * start at different y), else by their layout y. Layout x is only used for ordering:
 * mixing layout positions with canvas widths would tear word gaps open.
 */
function explode(
  glyphs: GlyphDraw[],
  measure: (text: string, g: GlyphDraw) => number,
): Array<Array<{ g: GlyphDraw; w: number; x: number }>> {
  const byLine = new Map<number, GlyphDraw[]>()
  const letters = glyphs.filter((x) => !x.image)
  const tall = new Map<number, number>()
  const lineKey = (g: GlyphDraw) => g.line ?? Math.round(g.y)
  for (const g of letters) {
    const key = lineKey(g)
    tall.set(key, Math.max(tall.get(key) ?? 0, g.fontSize))
  }
  // a picture (an equation, a picture bullet) starts higher than the letters of its line:
  // it joins the line of letters it overlaps most instead of making a line of its own
  for (const g of [...letters, ...glyphs.filter((x) => x.image)]) {
    let key = lineKey(g)
    if (g.image && g.line == null) {
      const end = g.y + (g.imageH ?? g.fontSize)
      let most = 0
      for (const [k, h] of tall) {
        const shared = Math.min(end, k + h) - Math.max(g.y, k)
        if (shared > most) [most, key] = [shared, k]
      }
    }
    const arr = byLine.get(key)
    if (arr) arr.push(g)
    else byLine.set(key, [g])
  }
  const lines: Array<Array<{ g: GlyphDraw; w: number; x: number }>> = []
  for (const key of [...byLine.keys()].sort((a, b) => a - b)) {
    const runs = byLine.get(key)!.sort((a, b) => a.x - b.x)
    const line: Array<{ g: GlyphDraw; w: number; x: number }> = []
    let x = 0
    for (const g of runs) {
      // letterSpacing carries justify spread from the straight layout — the repacked
      // warp text must not inherit it. Reflections are dropped (a mirrored warp copy
      // would need its own transform pass; omitting reads better than misplacing).
      let runOff = 0
      // an equation or a picture bullet is one thing drawn as a picture: it rides the warp
      // whole, as one glyph as wide as the picture
      if (g.image) {
        const w = g.imageW ?? g.fontSize
        line.push({
          g: { ...g, letterSpacing: 0, highlight: undefined, reflection: undefined },
          w,
          x,
        })
        x += w
        continue
      }
      for (const ch of [...g.text]) {
        const w = measure(ch, g)
        if (ch.trim()) {
          const cg: GlyphDraw = {
            ...g,
            text: ch,
            letterSpacing: 0,
            highlight: undefined,
            reflection: undefined,
          }

          // Run-local gradients: shift the ramp by the character's offset inside the
          // run so the letters together still paint one continuous gradient
          if (cg.fillLinearGradientStartPoint && cg.fillLinearGradientEndPoint) {
            cg.fillLinearGradientStartPoint = {
              x: cg.fillLinearGradientStartPoint.x - runOff,
              y: cg.fillLinearGradientStartPoint.y,
            }
            cg.fillLinearGradientEndPoint = {
              x: cg.fillLinearGradientEndPoint.x - runOff,
              y: cg.fillLinearGradientEndPoint.y,
            }
          }
          line.push({ g: cg, w, x })
        }
        x += w
        runOff += w
      }
    }
    if (line.length) lines.push(line)
  }
  return lines
}

type Line = ReturnType<typeof explode>[number]

/** Center-anchored glyph whose local x and y axes land on the vectors (ax, ay) and (bx, by) */
function affineGlyph(
  g: GlyphDraw,
  w: number,
  h: number,
  c: Pt,
  ax: number,
  ay: number,
  bx: number,
  by: number,
  drop = 0,
): GlyphDraw {
  const sx = Math.hypot(ax, ay) || 1e-3
  const cos = ax / sx
  const sin = ay / sx
  const across = by * cos - bx * sin
  // where the two axes fold onto each other (the ends of a ring) the exact map has no
  // area and the rasterizer smears it: keep a sliver instead
  const floor = Math.max(0.2 * Math.hypot(bx, by), 1e-3)
  const sy = Math.abs(across) < floor ? (across < 0 ? -floor : floor) : across
  return {
    ...g,
    x: c[0],
    y: c[1],
    offsetX: w / 2,
    offsetY: h / 2 - drop,
    rotation: (Math.atan2(ay, ax) * 180) / Math.PI,
    scaleX: sx,
    scaleY: sy,
    skewX: pin(-3, (bx * cos + by * sin) / sy, 3),
  }
}

const tallest = (line: Line): number => line.reduce((m, c) => Math.max(m, c.g.fontSize), 0)
/** How far below the line box's top a smaller glyph starts to share the tallest one's baseline */
const baselineDrop = (tall: number, g: GlyphDraw): number =>
  g.image ? 0 : 0.8 * (tall - g.fontSize)

/** A curve re-read by distance along it */
function byLength(c: Curve): { len: number; at: (s: number) => Pt } {
  const N = 96
  const pts = Array.from({ length: N + 1 }, (_, i) => c(i / N))
  const cum = [0]
  for (let i = 1; i <= N; i++)
    cum.push(cum[i - 1]! + Math.hypot(pts[i]![0] - pts[i - 1]![0], pts[i]![1] - pts[i - 1]![1]))
  const len = cum[N]!
  const at = (s: number): Pt => {
    const t = pin(0, s, len)
    let i = 1
    while (i < N && cum[i]! < t) i++
    const f = (t - cum[i - 1]!) / (cum[i]! - cum[i - 1]! || 1)
    const p = pts[i - 1]!
    const q = pts[i]!
    return [p[0] + (q[0] - p[0]) * f, p[1] + (q[1] - p[1]) * f]
  }
  return { len, at }
}

/** Lay the lines on the preset's bands: lines beyond the band count share bands evenly */
function rideBands(lines: Line[], bands: Band[], align: string | undefined): GlyphDraw[] {
  const n = lines.length
  const k = bands.length
  const bandOf = (i: number) => (n <= k ? i : Math.floor((i * k) / n))
  const share = bands.map((_, b) => lines.filter((_l, i) => bandOf(i) === b).length)
  const seen = bands.map(() => 0)
  const out: GlyphDraw[] = []
  for (const [li, line] of lines.entries()) {
    const b = bandOf(li)
    const band = bands[b]!
    const j = seen[b]!++
    const lineW = Math.max(
      line.reduce((s, c) => Math.max(s, c.x + c.w), 0),
      1,
    )
    const tall = tallest(line)
    const localH = tall * 1.2
    if (band.bottom) {
      const m = share[b]!
      const at = (u: number, f: number): Pt => {
        const t = band.top(pin(0, u, 1))
        const q = band.bottom!(pin(0, u, 1))
        return [t[0] + (q[0] - t[0]) * f, t[1] + (q[1] - t[1]) * f]
      }
      for (const { g, w, x } of line) {
        const u0 = x / lineW
        const u1 = (x + w) / lineW
        const um = (u0 + u1) / 2
        const top = at(um, j / m)
        const bot = at(um, (j + 1) / m)
        const l = at(u0, (j + 0.5) / m)
        const r = at(u1, (j + 0.5) / m)
        out.push(
          affineGlyph(
            g,
            w,
            localH,
            [(top[0] + bot[0]) / 2, (top[1] + bot[1]) / 2],
            (r[0] - l[0]) / w,
            (r[1] - l[1]) / w,
            (bot[0] - top[0]) / localH,
            (bot[1] - top[1]) / localH,
            baselineDrop(tall, g),
          ),
        )
      }
      continue
    }
    const { len, at } = byLength(band.top)
    const fit = Math.min(1, len / lineW)
    const s0 = (len - lineW * fit) * (align === 'center' ? 0.5 : align === 'right' ? 1 : 0)
    const pitch = Math.max(...line.map((c) => c.g.fontSize)) * 1.2
    for (const { g, w, x } of line) {
      const s = s0 + (x + w / 2) * fit
      const p = at(s)
      const p0 = at(s - 1)
      const p1 = at(s + 1)
      const tl = Math.hypot(p1[0] - p0[0], p1[1] - p0[1]) || 1
      const tx = (p1[0] - p0[0]) / tl
      const ty = (p1[1] - p0[1]) / tl
      // the baseline sits on the path, a fifth of the size below the glyph center; further
      // lines stack on the far side
      const drop = (j * pitch - g.fontSize * 0.2) * fit
      out.push(
        affineGlyph(
          g,
          w,
          g.fontSize * 1.2,
          [p[0] - ty * drop, p[1] + tx * drop],
          tx * fit,
          ty * fit,
          -ty * fit,
          tx * fit,
        ),
      )
    }
  }
  return out
}

/**
 * Warp a shape's glyphs. Returns null when the preset is unsupported (the caller keeps
 * the straight layout). `measure` must use the same font stack Konva draws with.
 */
export function warpGlyphs(
  glyphs: GlyphDraw[],
  boxW: number,
  boxH: number,
  warp: { prst: string; adj?: Record<string, number> },
  measure: (text: string, g: GlyphDraw) => number,
  align?: 'left' | 'center' | 'right' | 'justify',
): GlyphDraw[] | null {
  const spec = WARPS[warp.prst]
  if (!spec || boxW <= 1 || boxH <= 1 || !glyphs.length) return null
  const lines = explode(glyphs, measure)
  if (!lines.length) return null
  const adjRaw = warp.adj?.adj ?? warp.adj?.adj1
  const a = ((adjRaw ?? spec.defAdj) / 100000) * boxH

  if (spec.bands) {
    const bands = spec.bands(boxW, boxH, adjRaw ?? spec.defAdj, warp.adj?.adj2 ?? spec.defAdj2 ?? 0)
    return rideBands(lines, bands, align)
  }

  const nLines = lines.length
  const out: GlyphDraw[] = []
  for (const [li, line] of lines.entries()) {
    const lineW = Math.max(
      line.reduce((s, c) => Math.max(s, c.x + c.w), 0),
      1,
    )
    // Each line gets an equal horizontal band of the box
    const bandTop = (boxH / nLines) * li
    const bandH = boxH / nLines
    const tall = tallest(line)
    const localH = tall * 1.2
    // PowerPoint fits WordArt text uniformly (aspect kept) into the frame and centers
    // it; the warp curve then rides on top and may overflow the frame
    // 1.18: PowerPoint's fitted WordArt runs ~18% larger than a naive fit of the
    // canvas-measured width (calibrated against tdf114848 renders; text may overflow)
    const fit = Math.min((boxW / lineW) * 1.18, bandH / localH)
    const x0 = (boxW - lineW * fit) / 2
    for (const { g, w, x } of line) {
      const u = Math.min(Math.max((x + w / 2) / lineW, 0), 1)
      const cx = x0 + (x + w / 2) * fit
      if (spec.envelope) {
        const [t, b] = spec.envelope(u)
        const syChar = Math.max(((b - t) * bandH) / localH, 0.05)
        out.push({
          ...g,
          x: cx,
          y: bandTop + ((t + b) / 2) * bandH,
          scaleX: fit,
          scaleY: syChar,
          rotation: 0,
          offsetX: w / 2,
          offsetY: localH / 2 - baselineDrop(tall, g),
        })
      } else {
        const yCenter = bandTop + bandH / 2 + spec.baseline!(u, a)
        const rot = spec.tangent
          ? (Math.atan2(
              spec.baseline!(Math.min(u + 0.02, 1), a) - spec.baseline!(Math.max(u - 0.02, 0), a),
              0.04 * boxW,
            ) *
              180) /
            Math.PI
          : 0
        out.push({
          ...g,
          x: cx,
          y: yCenter,
          scaleX: fit,
          scaleY: fit,
          rotation: rot,
          offsetX: w / 2,
          offsetY: localH / 2 - baselineDrop(tall, g),
        })
      }
    }
  }
  return out
}

/**
 * Text under a 3-D rotation: each run moves to where the camera puts it and takes the
 * map's turn and stretch. The shear a run's own outline would get is left out.
 */
export function tiltGlyphs(
  glyphs: GlyphDraw[],
  boxW: number,
  boxH: number,
  m: { a: number; b: number; c: number; d: number },
  measure: (text: string, g: GlyphDraw) => number,
): GlyphDraw[] {
  const sx = Math.hypot(m.a, m.b)
  if (sx < 1e-3) return glyphs
  const sy = (m.a * m.d - m.b * m.c) / sx
  const turn = (Math.atan2(m.b, m.a) * 180) / Math.PI
  return glyphs.map((g) => {
    const centred = g.offsetX != null
    const w = centred ? g.offsetX! * 2 : g.image ? (g.imageW ?? g.fontSize) : measure(g.text, g)
    const h = centred ? (g.offsetY ?? 0) * 2 : g.image ? (g.imageH ?? g.fontSize) : g.fontSize * 1.2
    const x = (centred ? g.x : g.x + w / 2) - boxW / 2
    const y = (centred ? g.y : g.y + h / 2) - boxH / 2
    return {
      ...g,
      x: boxW / 2 + m.a * x + m.c * y,
      y: boxH / 2 + m.b * x + m.d * y,
      offsetX: w / 2,
      offsetY: h / 2,
      scaleX: (g.scaleX ?? 1) * sx,
      scaleY: (g.scaleY ?? 1) * sy,
      rotation: (g.rotation ?? 0) + turn,
    }
  })
}

/**
 * The map 3-D rotated text is drawn with: the text's own camera, else the camera that
 * tilts the shape it sits on (an in-plane spin is already in the shape's rotation).
 */
export function textTilt(shape: ShapeRenderNode): ReturnType<typeof planeAffine> {
  const own = shape.text?.scene3d && planeAffine(shape.text.scene3d)
  if (own) return own
  return shape.scene3d && shape.extrusion && inPlaneRotationDeg(shape.scene3d) === null
    ? planeAffine(shape.scene3d)
    : null
}
