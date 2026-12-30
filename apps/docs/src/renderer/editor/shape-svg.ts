/**
 * Preset shape geometry for docs: gallery previews and textbox shape
 * backgrounds share the geometry the saved OOXML prstGeom describes.
 * The shape visual is a data-URI SVG background so the box DOM stays a plain
 * div (textbox sub-editors replaceChildren() the box on mount).
 */
import {
  isPillPreset,
  presetPath,
  presetPolygon,
} from '../../../../../packages/pptx-render/src/preset-geometry'

import type { TextFill } from '@genoffice/docx-engine'

const R = (v: number) => Math.round(v * 100) / 100

function polygonPathD(pts: number[]): string {
  const parts: string[] = []
  for (let i = 0; i < pts.length; i += 2) {
    parts.push(`${i === 0 ? 'M' : 'L'} ${R(pts[i]!)} ${R(pts[i + 1]!)}`)
  }
  return parts.join(' ') + ' Z'
}

function roundRectPathD(w: number, h: number, r: number): string {
  return (
    `M ${R(r)} 0 L ${R(w - r)} 0 A ${R(r)} ${R(r)} 0 0 1 ${R(w)} ${R(r)} L ${R(w)} ${R(h - r)} ` +
    `A ${R(r)} ${R(r)} 0 0 1 ${R(w - r)} ${R(h)} L ${R(r)} ${R(h)} A ${R(r)} ${R(r)} 0 0 1 0 ${R(h - r)} ` +
    `L 0 ${R(r)} A ${R(r)} ${R(r)} 0 0 1 ${R(r)} 0 Z`
  )
}

interface ShapePaths {
  /** fill + stroke */
  main?: string
  /** fill only */
  fillOnly?: string
  /** stroke only (braces, arcs) */
  strokeOnly?: string
  /** arrowheads: filled in the line colour, never dashed */
  heads?: string
}

/** a:headEnd / a:tailEnd w and len; absent = med */
export interface ArrowEndSize {
  w?: 'sm' | 'lg'
  len?: 'sm' | 'lg'
}

const ARROW_MULTIPLE = { sm: 2, med: 3, lg: 5 }
/** Word sizes the heads of a line thinner than 2pt as if it were 2pt wide (probe 2026-12-23) */
const ARROW_FLOOR_PX = (2 * 96) / 72
/** the line runs 1pt into its head (probe 2026-12-23) */
const ARROW_LAP_PX = 96 / 72
const DEFAULT_OPEN_STROKE_PX = 2.5

interface HeadDims {
  len: number
  half: number
}

/** DrawingML: head length and width are multiples of the line width */
function headDims(strokePx: number | undefined, size?: ArrowEndSize): HeadDims {
  const base = Math.max(strokePx ?? DEFAULT_OPEN_STROKE_PX, ARROW_FLOOR_PX)
  return {
    len: ARROW_MULTIPLE[size?.len ?? 'med'] * base,
    half: (ARROW_MULTIPLE[size?.w ?? 'med'] * base) / 2,
  }
}

/** Filled triangle with its tip at (x2,y2), pointing away from (x1,y1). */
function arrowHeadD(x1: number, y1: number, x2: number, y2: number, d: HeadDims): string {
  const dx = x2 - x1
  const dy = y2 - y1
  const l = Math.hypot(dx, dy) || 1
  const ux = dx / l
  const uy = dy / l
  const bx = x2 - ux * d.len
  const by = y2 - uy * d.len
  return `M ${R(bx - uy * d.half)} ${R(by + ux * d.half)} L ${R(x2)} ${R(y2)} L ${R(bx + uy * d.half)} ${R(by - ux * d.half)} Z`
}

/** how far a line pulls back from an arrowed end, so its butt stays inside the head */
const headTrim = (d: HeadDims | null, room: number): number =>
  d ? Math.max(0, Math.min(d.len - ARROW_LAP_PX, room)) : 0

/** Straight line kinds: saved with cy=0 (Word's horizontal line), drawn level. */
export function isStraightLineKind(prst: string | undefined): boolean {
  return prst === 'line' || prst === 'lineArrow' || prst === 'lineArrowDouble'
}

/** Diagonal / flip state of a straight connector with a real vertical extent. */
export interface LineRenderOpts {
  diag?: boolean
  vert?: boolean
  flipH?: boolean
  flipV?: boolean
  /** dashed / dotted, or an a:prstDash value */
  dash?: string
  /** the fill when it is a gradient */
  gradient?: ShapeGradient
  /** a:ln a:pattFill: the stroke is a hatched band */
  hatch?: LineHatch
  /** a:prstGeom a:avLst guide values of a preset that is not a line */
  adjust?: Record<string, number>
  /** arrow ends of an open outline (an arc): a:headEnd is its start, a:tailEnd its end */
  ends?: 'head' | 'tail' | 'both'
  /** sizes of the arrowed ends; a single-headed straight line reads whichever is set */
  endSizes?: { head?: ArrowEndSize; tail?: ArrowEndSize }
  /** the box draws the heads in a layer of its own that reaches past its edges
   *  (shapeBackgroundCss): the background would cut a head lying on an edge */
  headsOverlay?: boolean
}

export type ShapeGradient = Extract<TextFill, { kind: 'gradient' }>

/** a:prstDash values as dash and gap lengths, in widths of the line */
export const DASH_UNITS: Record<string, readonly number[]> = {
  dashed: [3, 1],
  dotted: [1, 1],
  sysDot: [1, 1],
  sysDash: [3, 1],
  dot: [1, 3],
  dash: [4, 3],
  dashDot: [4, 3, 1, 3],
  lgDash: [8, 3],
  lgDashDot: [8, 3, 1, 3],
  lgDashDotDot: [8, 3, 1, 3, 1, 3],
  sysDashDot: [3, 1, 1, 1],
  sysDashDotDot: [3, 1, 1, 1, 1, 1],
}

export const dashArray = (dash: string, width: number): string =>
  (DASH_UNITS[dash] ?? DASH_UNITS.dashed).map((n) => R(n * width)).join(' ')

/** the gradient as an SVG paint over a w x h outline, laid as the CSS one is (textFillGradientCss) */
export function gradientSvg(fill: ShapeGradient, w: number, h: number): string {
  const stops = fill.stops
    .map(
      ({ pos, color, alpha }) =>
        `<stop offset="${R(pos * 100)}%" stop-color="#${color}"` +
        `${alpha !== undefined ? ` stop-opacity="${alpha}"` : ''}/>`,
    )
    .join('')
  if (!fill.path) {
    const turn = (fill.angleDeg * Math.PI) / 180
    const [ux, uy] = [Math.cos(turn), Math.sin(turn)]
    const half = (Math.abs(w * ux) + Math.abs(h * uy)) / 2
    return (
      `<linearGradient id="sg" gradientUnits="userSpaceOnUse" x1="${R(w / 2 - ux * half)}" y1="${R(h / 2 - uy * half)}" ` +
      `x2="${R(w / 2 + ux * half)}" y2="${R(h / 2 + uy * half)}">${stops}</linearGradient>`
    )
  }
  const { l, t, r, b } = fill.fillToRect ?? { l: 0, t: 0, r: 0, b: 0 }
  const x = (l + 100000 - r) / 200000
  const y = (t + 100000 - b) / 200000
  const far = (at: number) => Math.max(Math.abs(at), Math.abs(1 - at))
  // a circle keeps round; the other two are drawn as an ellipse of the box
  return fill.path === 'circle'
    ? `<radialGradient id="sg" gradientUnits="userSpaceOnUse" cx="${R(x * w)}" cy="${R(y * h)}" r="${R(Math.hypot(far(x) * w, far(y) * h))}">${stops}</radialGradient>`
    : `<radialGradient id="sg" cx="${x}" cy="${y}" r="${R(Math.hypot(far(x), far(y)))}">${stops}</radialGradient>`
}

/** Pattern-filled stroke (DrawingML preset name, background hex; the stroke color is the foreground) */
export interface LineHatch {
  prst: string
  bg?: string
}

/** period and stroke of the diagonal hatch presets, in the points of their 8 x 8 tile */
const DIAG_HATCH: Record<string, readonly [period: number, width: number]> = {
  lt: [4, 1],
  dk: [4, 2],
  wd: [8, 3],
}
const PX_PER_PT = 96 / 72

/** `<pattern id="lh">` of a diagonal hatch preset; null for the presets drawn solid */
export function hatchPatternSvg(hatch: LineHatch, fgHex: string): string | null {
  const m = /^(lt|dk|wd)(Up|Dn)Diag$/.exec(hatch.prst)
  if (!m) return null
  const [p, width] = DIAG_HATCH[m[1]].map((v) => R(v * PX_PER_PT))
  // three strokes cover the tile's corners so the hatch tiles without seams
  const up = m[2] === 'Up'
  const d = [-1, 0, 1]
    .map((k) => `M ${R(k * p)} ${up ? p : 0} L ${R((k + 1) * p)} ${up ? 0 : p}`)
    .join(' ')
  return (
    `<pattern id="lh" width="${p}" height="${p}" patternUnits="userSpaceOnUse">` +
    (hatch.bg ? `<rect width="${p}" height="${p}" fill="#${hatch.bg}"/>` : '') +
    `<path d="${d}" stroke="#${fgHex}" stroke-width="${R(width * Math.SQRT1_2)}" stroke-linecap="square"/>` +
    '</pattern>'
  )
}

/**
 * Straight connector inside its box: level at the vertical center by default;
 * corner-to-corner when the shape has a real vertical extent (flips pick the
 * diagonal — flipV runs bottom-left → top-right). flipH also reverses level
 * lines so a head-only arrow (drawn at the path end) points the right way.
 */
function straightLinePaths(
  prst: string,
  w: number,
  h: number,
  line?: LineRenderOpts,
  strokePx?: number,
): ShapePaths {
  const x1 = line?.vert ? w / 2 : line?.flipH ? w : 0
  const x2 = w - x1
  let y1 = h / 2
  let y2 = y1
  if (line?.diag || line?.vert) {
    y1 = line.flipV ? h : 0
    y2 = h - y1
  }
  return straightArrowPaths(prst, x1, y1, x2, y2, line, strokePx)
}

function straightArrowPaths(
  prst: string,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  line?: LineRenderOpts,
  strokePx?: number,
): ShapePaths {
  if (prst === 'line') return { strokeOnly: `M ${R(x1)} ${R(y1)} L ${R(x2)} ${R(y2)}` }
  const sizes = line?.endSizes
  const end = headDims(strokePx, prst === 'lineArrow' ? (sizes?.tail ?? sizes?.head) : sizes?.tail)
  const start = prst === 'lineArrowDouble' ? headDims(strokePx, sizes?.head) : null
  const length = Math.hypot(x2 - x1, y2 - y1) || 1
  const ux = (x2 - x1) / length
  const uy = (y2 - y1) / length
  const room = start ? length / 2 : length
  const a = headTrim(start, room)
  const b = headTrim(end, room)
  const heads = [arrowHeadD(x1, y1, x2, y2, end)]
  if (start) heads.push(arrowHeadD(x2, y2, x1, y1, start))
  return {
    strokeOnly: `M ${R(x1 + ux * a)} ${R(y1 + uy * a)} L ${R(x2 - ux * b)} ${R(y2 - uy * b)}`,
    heads: heads.join(' '),
  }
}

/** Stroke-only line/connector kinds (gallery preview traces the diagonal). */
function linePaths(prst: string, w: number, h: number): ShapePaths | null {
  if (isStraightLineKind(prst)) return straightArrowPaths(prst, 0, 0, w, h)
  if (prst === 'lineBent')
    return { strokeOnly: `M 0 0 L ${R(w / 2)} 0 L ${R(w / 2)} ${R(h)} L ${R(w)} ${R(h)}` }
  if (prst === 'lineCurved')
    return { strokeOnly: `M 0 0 C ${R(w * 0.6)} 0 ${R(w * 0.4)} ${R(h)} ${R(w)} ${R(h)}` }
  return null
}

type Pt = readonly [number, number]

/** an open single M / L / Q / C path as a polyline; null for any other path */
function flattenOpenPath(d: string): Pt[] | null {
  const tokens = d.trim().split(/\s+/)
  const pts: Pt[] = []
  const STEPS = 24
  for (let i = 0; i < tokens.length;) {
    const cmd = tokens[i++]
    const take = cmd === 'M' || cmd === 'L' ? 2 : cmd === 'Q' ? 4 : cmd === 'C' ? 6 : 0
    const n = tokens.slice(i, i + take).map(Number)
    i += take
    if (!take || n.length < take || n.some((v) => !Number.isFinite(v))) return null
    if (cmd === 'M' ? pts.length > 0 : pts.length === 0) return null
    if (take === 2) {
      pts.push([n[0], n[1]])
      continue
    }
    const [x0, y0] = pts[pts.length - 1]
    for (let k = 1; k <= STEPS; k++) {
      const t = k / STEPS
      const u = 1 - t
      if (take === 4)
        pts.push([
          u * u * x0 + 2 * u * t * n[0] + t * t * n[2],
          u * u * y0 + 2 * u * t * n[1] + t * t * n[3],
        ])
      else
        pts.push([
          u * u * u * x0 + 3 * u * u * t * n[0] + 3 * u * t * t * n[2] + t * t * t * n[4],
          u * u * u * y0 + 3 * u * u * t * n[1] + 3 * u * t * t * n[3] + t * t * t * n[5],
        ])
    }
  }
  return pts.length >= 2 ? pts : null
}

/** where the polyline, walked from its first point, first lies `dist` away from that
 *  point: the vertices from there on, led by the crossing itself */
function fromDistance(pts: Pt[], dist: number): Pt[] | null {
  const [ox, oy] = pts[0]
  for (let i = 1; i < pts.length; i++) {
    const far = Math.hypot(pts[i][0] - ox, pts[i][1] - oy)
    if (far < dist) continue
    const near = Math.hypot(pts[i - 1][0] - ox, pts[i - 1][1] - oy)
    const t = far === near ? 0 : (dist - near) / (far - near)
    const cut: Pt = [
      pts[i - 1][0] + (pts[i][0] - pts[i - 1][0]) * t,
      pts[i - 1][1] + (pts[i][1] - pts[i - 1][1]) * t,
    ]
    return [cut, ...pts.slice(i)]
  }
  return null
}

/** An open outline with arrowheads at its ends: each head points along the chord of
 *  its own length and the outline stops inside it (Word draws the heads of a dashed
 *  arc as whole triangles on the end points, probe 2026-12-23) */
export function openPathArrows(
  d: string,
  ends: 'head' | 'tail' | 'both',
  strokePx?: number,
  sizes?: { head?: ArrowEndSize; tail?: ArrowEndSize },
): { strokeOnly: string; heads: string } {
  let pts = flattenOpenPath(d)
  if (!pts) return { strokeOnly: d, heads: '' }
  const heads: string[] = []
  const both = ends === 'both'
  // the start first, then the reversed outline's start
  for (const end of ['head', 'tail'] as const) {
    if (both || ends === end) {
      const dims = headDims(strokePx, sizes?.[end])
      const [tx, ty] = pts[0]
      const aim = fromDistance(pts, dims.len)?.[0] ?? pts[pts.length - 1]
      heads.push(arrowHeadD(aim[0], aim[1], tx, ty, dims))
      const chord = Math.hypot(pts[pts.length - 1][0] - tx, pts[pts.length - 1][1] - ty)
      const trim = headTrim(dims, both ? chord / 2 : chord)
      pts = (trim > 0 && fromDistance(pts, trim)) || pts
    }
    pts = [...pts].reverse()
  }
  return {
    strokeOnly: pts.map(([x, y], i) => `${i ? 'L' : 'M'} ${R(x)} ${R(y)}`).join(' '),
    heads: heads.join(' '),
  }
}

/** Preset → path channels in a w×h box; null when the geometry is unknown. */
export function shapePaths(
  prst: string,
  w: number,
  h: number,
  adjust?: Record<string, number>,
): ShapePaths | null {
  const line = linePaths(prst, w, h)
  if (line) return line
  const poly = presetPolygon(prst, w, h, adjust)
  if (poly) return { main: polygonPathD(poly) }
  const path = presetPath(prst, w, h, adjust)
  if (path) return { main: path.path, fillOnly: path.fillPath, strokeOnly: path.strokePath }
  // Alternate Process is a rounded rectangle, not a pill like Terminator
  if (prst === 'roundRect' || prst === 'flowChartAlternateProcess')
    return { main: roundRectPathD(w, h, Math.min(w, h) * 0.16667) }
  if (isPillPreset(prst)) return { main: roundRectPathD(w, h, Math.min(w, h) / 2) }
  if (prst === 'ellipse') {
    const rx = w / 2
    const ry = h / 2
    return {
      main: `M 0 ${R(ry)} A ${R(rx)} ${R(ry)} 0 1 1 ${R(w)} ${R(ry)} A ${R(rx)} ${R(ry)} 0 1 1 0 ${R(ry)} Z`,
    }
  }
  if (prst === 'rect' || prst === 'flowChartProcess')
    return { main: `M 0 0 L ${R(w)} 0 L ${R(w)} ${R(h)} L 0 ${R(h)} Z` }
  return null
}

/** Stroke-only outline for gallery preview cells. */
export function shapePreviewPathD(prst: string, w: number, h: number): string | null {
  const paths = shapePaths(prst, w, h)
  if (!paths) return null
  return [paths.main, paths.fillOnly, paths.strokeOnly, paths.heads].filter(Boolean).join(' ')
}

/** extent of the drawn path inside a w x h box and its margin to the box edges */
export interface PathSpan {
  w: number
  h: number
  padX: number
  padY: number
}

/** The path keeps 1px to each edge of its box; a box too small for that keeps only the
 *  half stroke that has to stay inside it, so a tiny shape is drawn whole. */
export function pathSpan(
  w: number,
  h: number,
  borderHex?: string,
  strokeWidthPx?: number,
): PathSpan {
  const strokeHalf = borderHex ? Math.max(0.5, strokeWidthPx ?? 2.5) / 2 : 0
  const axis = (size: number): [number, number] => {
    if (size >= 10) return [size - 2, 1]
    const pad = Math.max(0, Math.min(1, strokeHalf, size / 2))
    return [R(size - 2 * pad), R(pad)]
  }
  const [pw, padX] = axis(w)
  const [ph, padY] = axis(h)
  return { w: pw, h: ph, padX, padY }
}

/** a:xfrm flipH / flipV of a drawn outline: mirrored about the middle of its box */
export interface ShapeMirror {
  h?: boolean
  v?: boolean
}

interface ShapeDrawing {
  paths: ShapePaths
  span: PathSpan
  /** mirror of the drawn paths; a straight line's flips already chose its end points */
  mirror?: ShapeMirror
}

function shapeDrawing(
  prst: string,
  w: number,
  h: number,
  borderHex?: string,
  line?: LineRenderOpts,
  strokeWidthPx?: number,
  mirror?: ShapeMirror,
): ShapeDrawing | null {
  const straight = isStraightLineKind(prst)
  const span = pathSpan(w, h, borderHex, strokeWidthPx)
  const paths = straight
    ? straightLinePaths(prst, span.w, span.h, line, strokeWidthPx)
    : shapePaths(prst, span.w, span.h, line?.adjust)
  if (!paths) return null
  if (!straight && line?.ends && paths.strokeOnly && !paths.main)
    Object.assign(paths, openPathArrows(paths.strokeOnly, line.ends, strokeWidthPx, line.endSizes))
  return { paths, span, mirror: straight ? undefined : mirror }
}

/**
 * Shape visual as a CSS background-image url() (data-URI SVG at the box's
 * pixel size, insets included so the stroke isn't clipped at the edges).
 */
export function shapeBackgroundImage(
  prst: string,
  w: number,
  h: number,
  fillHex?: string,
  borderHex?: string,
  line?: LineRenderOpts,
  strokeWidthPx?: number,
  mirror?: ShapeMirror,
): string | null {
  const drawing = shapeDrawing(prst, w, h, borderHex, line, strokeWidthPx, mirror)
  if (!drawing) return null
  return pathsBackgroundImage(
    drawing.paths,
    drawing.span,
    w,
    h,
    fillHex,
    borderHex,
    strokeWidthPx,
    drawing.mirror,
    line?.dash,
    line?.hatch,
    line?.gradient,
  )
}

/** viewBox of a box's drawing: the path span plus the insets that keep its stroke whole */
function drawingView(span: PathSpan, strokeWidth: number | undefined) {
  // a wide stroke needs more than the historical 1px inset, or the SVG viewport
  // clips it at the edges of the box: grow the viewBox symmetrically around it
  const grow = strokeWidth === undefined ? 0 : Math.max(0, R(strokeWidth / 2 - 0.5))
  const insetX = R(span.padX + grow)
  const insetY = R(span.padY + grow)
  return { insetX, insetY, viewW: R(span.w + 2 * insetX), viewH: R(span.h + 2 * insetY) }
}

const mirrored = (parts: string, span: PathSpan, mirror?: ShapeMirror): string =>
  mirror?.h || mirror?.v
    ? `<g transform="translate(${mirror.h ? span.w : 0} ${mirror.v ? span.h : 0}) scale(${mirror.h ? -1 : 1} ${mirror.v ? -1 : 1})">` +
      parts +
      '</g>'
    : parts

const svgUrl = (svg: string): string => `url("data:image/svg+xml,${encodeURIComponent(svg)}")`

function pathsBackgroundImage(
  paths: ShapePaths,
  span: PathSpan,
  w: number,
  h: number,
  fillHex?: string,
  borderHex?: string,
  strokeWidthPx?: number,
  mirror?: ShapeMirror,
  dash?: string,
  hatch?: LineHatch,
  gradient?: ShapeGradient,
): string {
  const fill = gradient ? 'url(#sg)' : fillHex ? `#${fillHex}` : 'none'
  const pattern = hatch && borderHex ? hatchPatternSvg(hatch, borderHex) : null
  const stroke = pattern ? 'url(#lh)' : borderHex ? `#${borderHex}` : 'none'
  // authored outline width (a:ln w in px); absent keeps the historical 2 / 2.5
  const strokeWidth = strokeWidthPx === undefined ? undefined : R(Math.max(0.5, strokeWidthPx))
  const dashes = (width: number) => (dash ? ` stroke-dasharray="${dashArray(dash, width)}"` : '')
  const parts: string[] = []
  if (paths.main)
    parts.push(
      `<path d="${paths.main}" fill="${fill}" stroke="${stroke}" stroke-width="${strokeWidth ?? 2}"` +
        (stroke === 'none' ? '' : dashes(strokeWidth ?? 2)) +
        '/>',
    )
  if (paths.fillOnly) parts.push(`<path d="${paths.fillOnly}" fill="${fill}" stroke="none"/>`)
  if (paths.strokeOnly)
    parts.push(
      `<path d="${paths.strokeOnly}" fill="none" ` +
        `stroke="${stroke === 'none' ? fill : stroke}" stroke-width="${strokeWidth ?? DEFAULT_OPEN_STROKE_PX}"` +
        dashes(strokeWidth ?? DEFAULT_OPEN_STROKE_PX) +
        '/>',
    )
  if (paths.heads) parts.push(headsSvg(paths.heads, fillHex, borderHex))
  const { insetX, insetY, viewW, viewH } = drawingView(span, strokeWidth)
  // printToPDF honors the intrinsic ratio over background-size 100% 100%: a
  // box whose live height differs from the measured one shrank uniformly
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="${-insetX} ${-insetY} ${viewW} ${viewH}" preserveAspectRatio="none">` +
    (pattern || gradient
      ? `<defs>${pattern ?? ''}${gradient ? gradientSvg(gradient, span.w, span.h) : ''}</defs>`
      : '') +
    mirrored(parts.join(''), span, mirror) +
    '</svg>'
  return svgUrl(svg)
}

const headsSvg = (d: string, fillHex?: string, borderHex?: string): string =>
  `<path d="${d}" fill="${borderHex ? `#${borderHex}` : fillHex ? `#${fillHex}` : 'none'}" stroke="none"/>`

/** how far past the box edges (px) the arrowheads of `d` can reach */
function headsReach(d: string, span: PathSpan): number {
  const n = d.split(' ').map(Number).filter(Number.isFinite)
  let reach = 0
  for (let i = 0; i + 1 < n.length; i += 2)
    reach = Math.max(reach, -n[i], n[i] - span.w, -n[i + 1], n[i + 1] - span.h)
  return Math.ceil(reach) + 1
}

/**
 * The arrowheads as a layer larger than the box (styles.css .doc-textbox ::after):
 * a head on an edge of the box reaches past it, where a background is cut. The
 * insets are percentages so the layer scales with the live box like the background.
 */
function headsOverlayCss(
  drawing: ShapeDrawing,
  w: number,
  h: number,
  fillHex?: string,
  borderHex?: string,
  strokeWidthPx?: number,
): string {
  const heads = drawing.paths.heads ?? ''
  const strokeWidth = strokeWidthPx === undefined ? undefined : R(Math.max(0.5, strokeWidthPx))
  const { insetX, insetY, viewW, viewH } = drawingView(drawing.span, strokeWidth)
  const reach = headsReach(heads, drawing.span)
  const rx = R((reach * viewW) / w)
  const ry = R((reach * viewH) / h)
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="${w + 2 * reach}" height="${h + 2 * reach}" ` +
    `viewBox="${R(-insetX - rx)} ${R(-insetY - ry)} ${R(viewW + 2 * rx)} ${R(viewH + 2 * ry)}" preserveAspectRatio="none">` +
    mirrored(headsSvg(heads, fillHex, borderHex), drawing.span, drawing.mirror) +
    '</svg>'
  return (
    `--shape-heads:${svgUrl(svg)};` +
    `--shape-heads-x:${R((-100 * reach) / w)}%;--shape-heads-y:${R((-100 * reach) / h)}%`
  )
}

/** Normalized a:custGeom path channels (TextboxDisplay.pathData, coords 0..1). */
export interface CustGeomPathData {
  path?: string
  fillPath?: string
  strokePath?: string
}

/** Scale a normalized path string ("M x y L x y … Z") into a w×h pixel box. */
function scaleNormPathD(d: string, w: number, h: number): string {
  let axis = 0
  return d
    .split(' ')
    .map((tok) => {
      const n = Number(tok)
      if (!Number.isFinite(n)) {
        axis = 0
        return tok
      }
      return String(R(n * (axis++ % 2 === 0 ? w : h)))
    })
    .join(' ')
}

/** custGeom visual as full CSS background properties (same pipeline as presets). */
export function custGeomBackgroundCss(
  geom: CustGeomPathData,
  w: number,
  h: number,
  fillHex?: string,
  borderHex?: string,
  strokeWidthPx?: number,
  mirror?: ShapeMirror,
  dash?: string,
  gradient?: ShapeGradient,
): string {
  const span = pathSpan(w, h, borderHex, strokeWidthPx)
  const { w: sw, h: sh } = span
  const paths: ShapePaths = {
    main: geom.path ? scaleNormPathD(geom.path, sw, sh) : undefined,
    fillOnly: geom.fillPath ? scaleNormPathD(geom.fillPath, sw, sh) : undefined,
    strokeOnly: geom.strokePath ? scaleNormPathD(geom.strokePath, sw, sh) : undefined,
  }
  const image = pathsBackgroundImage(
    paths,
    span,
    w,
    h,
    fillHex,
    borderHex,
    strokeWidthPx,
    mirror,
    dash,
    undefined,
    gradient,
  )
  return `background-image:${image};background-size:100% 100%;background-repeat:no-repeat`
}

/** Same visual as full CSS background properties (for style strings). */
export function shapeBackgroundCss(
  prst: string,
  w: number,
  h: number,
  fillHex?: string,
  borderHex?: string,
  line?: LineRenderOpts,
  strokeWidthPx?: number,
  mirror?: ShapeMirror,
): string | null {
  const drawing = shapeDrawing(prst, w, h, borderHex, line, strokeWidthPx, mirror)
  if (!drawing) return null
  const overlay = line?.headsOverlay && drawing.paths.heads
  const image = pathsBackgroundImage(
    overlay ? { ...drawing.paths, heads: undefined } : drawing.paths,
    drawing.span,
    w,
    h,
    fillHex,
    borderHex,
    strokeWidthPx,
    drawing.mirror,
    line?.dash,
    line?.hatch,
    line?.gradient,
  )
  return (
    `background-image:${image};background-size:100% 100%;background-repeat:no-repeat` +
    (overlay ? `;${headsOverlayCss(drawing, w, h, fillHex, borderHex, strokeWidthPx)}` : '')
  )
}

/** inset = cw·w + ch·h + cs·min(w,h) */
type InsetCoef = readonly [cw: number, ch: number, cs: number]
type RectCoef = readonly [l: InsetCoef, t: InsetCoef, r: InsetCoef, b: InsetCoef]

const Z: InsetCoef = [0, 0, 0]
const W = (c: number): InsetCoef => [c, 0, 0]
const H = (c: number): InsetCoef => [0, c, 0]
const S = (c: number): InsetCoef => [0, 0, c]
/** inscribed rect of the ellipse: (1 - 1/√2) / 2 per side */
const K = (1 - Math.SQRT1_2) / 2
const ELLIPSE: RectCoef = [W(K), H(K), W(K), H(K)]
const ROUND = S(0.04882)
const SNIP = S(1 / 12)

/**
 * OOXML presetShapeDefinitions text rectangles at the default adjust values,
 * as insets from the shape box. Every rect that is linear in w, h and
 * min(w,h) lives here; the few with a pin()/branch term are computed below.
 */
const TEXT_RECT_INSETS: Record<string, RectCoef> = {
  ellipse: ELLIPSE,
  chord: ELLIPSE,
  donut: ELLIPSE,
  noSmoking: ELLIPSE,
  smileyFace: ELLIPSE,
  teardrop: ELLIPSE,
  flowChartConnector: ELLIPSE,
  flowChartOr: ELLIPSE,
  flowChartSummingJunction: ELLIPSE,
  wedgeEllipseCallout: ELLIPSE,
  flowChartDelay: [Z, H(K), W(K), H(K)],
  flowChartTerminator: [W(0.04713), H(K), W(0.04713), H(K)],
  roundRect: [ROUND, ROUND, ROUND, ROUND],
  flowChartAlternateProcess: [ROUND, ROUND, ROUND, ROUND],
  wedgeRoundRectCallout: [ROUND, ROUND, ROUND, ROUND],
  round2DiagRect: [ROUND, ROUND, ROUND, ROUND],
  round2SameRect: [ROUND, ROUND, ROUND, Z],
  round1Rect: [Z, Z, ROUND, Z],
  snipRoundRect: [ROUND, ROUND, SNIP, Z],
  snip1Rect: [Z, SNIP, SNIP, Z],
  snip2SameRect: [SNIP, SNIP, SNIP, Z],
  snip2DiagRect: [SNIP, SNIP, SNIP, SNIP],
  horizontalScroll: [S(0.125), S(0.125), S(0.0625), S(0.125)],
  verticalScroll: [S(0.125), S(0.125), S(0.125), S(0.0625)],
  bevel: [S(0.125), S(0.125), S(0.125), S(0.125)],
  frame: [S(0.125), S(0.125), S(0.125), S(0.125)],
  plaque: [S(0.11785), S(0.11785), S(0.11785), S(0.11785)],
  octagon: [S(K), S(K), S(K), S(K)],
  can: [Z, S(0.25), Z, S(0.125)],
  cube: [Z, S(0.25), S(0.25), Z],
  foldedCorner: [Z, Z, Z, S(1 / 6)],
  diamond: [W(0.25), H(0.25), W(0.25), H(0.25)],
  flowChartDecision: [W(0.25), H(0.25), W(0.25), H(0.25)],
  flowChartSort: [W(0.25), H(0.25), W(0.25), H(0.25)],
  flowChartCollate: [W(0.25), H(0.25), W(0.25), H(0.25)],
  triangle: [W(0.25), H(0.5), W(0.25), Z],
  flowChartExtract: [W(0.25), H(0.5), W(0.25), Z],
  flowChartMerge: [W(0.25), Z, W(0.25), H(0.5)],
  rtTriangle: [W(1 / 12), H(7 / 12), W(5 / 12), H(1 / 12)],
  pentagon: [W(0.19098), H(0.23607), W(0.19098), Z],
  homePlate: [Z, Z, S(0.25), Z],
  heart: [W(1 / 6), H(0.25), W(1 / 6), H(1 / 3)],
  wave: [Z, H(0.25), Z, H(0.25)],
  doubleWave: [Z, H(0.125), Z, H(0.125)],
  ribbon: [W(0.25), H(1 / 6), W(0.25), Z],
  ribbon2: [W(0.25), Z, W(0.25), H(1 / 6)],
  diagStripe: [Z, Z, W(0.25), H(0.25)],
  rightArrow: [Z, H(0.25), S(0.25), H(0.25)],
  leftArrow: [S(0.25), H(0.25), Z, H(0.25)],
  leftRightArrow: [S(0.25), H(0.25), S(0.25), H(0.25)],
  notchedRightArrow: [S(0.25), H(0.25), S(0.25), H(0.25)],
  stripedRightArrow: [S(0.15625), H(0.25), S(0.25), H(0.25)],
  upArrow: [W(0.25), S(0.25), W(0.25), Z],
  downArrow: [W(0.25), Z, W(0.25), S(0.25)],
  upDownArrow: [W(0.25), S(0.25), W(0.25), S(0.25)],
  quadArrow: [S(0.1125), [0, 0.5, -0.1125], S(0.1125), [0, 0.5, -0.1125]],
  leftArrowCallout: [W(0.35023), Z, Z, Z],
  rightArrowCallout: [Z, Z, W(0.35023), Z],
  upArrowCallout: [Z, H(0.35023), Z, Z],
  downArrowCallout: [Z, Z, Z, H(0.35023)],
  star4: [W(0.41161), H(0.41161), W(0.41161), H(0.41161)],
  star5: [W(0.30902), H(0.38197), W(0.30902), H(0.23607)],
  star6: [W(1 / 6), H(0.25), W(1 / 6), H(0.25)],
  star7: [W(0.22252), H(0.19806), W(0.22252), H(0.24698)],
  star8: [W(0.15355), H(0.15355), W(0.15355), H(0.15355)],
  star10: [W(0.13819), H(0.25), W(0.13819), H(0.25)],
  star12: [W(0.23483), H(0.23483), W(0.23483), H(0.23483)],
  star16: [W(0.23483), H(0.23483), W(0.23483), H(0.23483)],
  star24: [W(0.23483), H(0.23483), W(0.23483), H(0.23483)],
  star32: [W(0.23483), H(0.23483), W(0.23483), H(0.23483)],
  sun: [W(0.32323), H(0.32323), W(0.32323), H(0.32323)],
  moon: [W(K), H(0.23949), W(0.5), H(0.23949)],
  cloud: [W(0.13782), H(0.15102), W(0.20894), H(0.19736)],
  cloudCallout: [W(0.13782), H(0.15102), W(0.20894), H(0.19736)],
  irregularSeal1: [W(0.21421), H(0.29259), W(0.22676), H(0.35477)],
  irregularSeal2: [W(0.2487), H(0.29546), W(0.32222), H(0.26227)],
  lightningBolt: [W(0.40542), H(0.34431), W(0.35569), H(0.33903)],
  gear6: [
    [0.14536, 0, 0.10639],
    [0, 0.14754, 0.10574],
    [0.14536, 0, 0.10639],
    [0, 0.14754, 0.10574],
  ],
  gear9: [
    [0.12631, 0, 0.07474],
    [0, 0.16781, 0.06644],
    [0.12631, 0, 0.07474],
    [0, 0.18967, 0.06207],
  ],
  circularArrow: [
    [K, 0, 0.04419],
    [0, K, 0.04419],
    [K, 0, 0.04419],
    [0, K, 0.04419],
  ],
  leftCircularArrow: [
    [K, 0, 0.04419],
    [0, K, 0.04419],
    [K, 0, 0.04419],
    [0, K, 0.04419],
  ],
  mathEqual: [W(0.13255), H(0.206), W(0.13255), H(0.206)],
  mathNotEqual: [W(0.13255), H(0.206), W(0.13255), H(0.206)],
  mathPlus: [W(0.13255), [0, 0.5, -0.1176], W(0.13255), [0, 0.5, -0.1176]],
  arc: [W(0.5), Z, Z, H(0.5)],
  blockArc: [Z, Z, Z, H(0.5)],
  // the spec's pie rect swaps t/r (known erratum): use the inscribed rect
  pie: ELLIPSE,
  leftBrace: [W(1 - 0.35355), S(0.02441), Z, S(0.02441)],
  rightBrace: [Z, S(0.02441), W(1 - 0.35355), S(0.02441)],
  leftBracket: [W(0.29289), S(0.02441), Z, S(0.02441)],
  rightBracket: [Z, S(0.02441), W(0.29289), S(0.02441)],
  flowChartDisplay: [W(1 / 6), Z, W(1 / 6), Z],
  flowChartMagneticDrum: [W(1 / 6), Z, W(1 / 3), Z],
  flowChartManualOperation: [W(0.2), Z, W(0.2), Z],
  flowChartPreparation: [W(0.2), Z, W(0.2), Z],
  flowChartPredefinedProcess: [W(0.125), Z, W(0.125), Z],
  flowChartInternalStorage: [W(0.125), H(0.125), Z, Z],
  flowChartManualInput: [Z, H(0.2), Z, Z],
  flowChartPunchedTape: [Z, H(0.2), Z, H(0.2)],
  flowChartMagneticDisk: [Z, H(1 / 3), Z, H(1 / 6)],
  flowChartOffpageConnector: [Z, Z, Z, H(0.2)],
  flowChartDocument: [Z, Z, Z, H(0.19806)],
  flowChartMultidocument: [Z, H(0.17014), W(0.13912), H(0.03787)],
}

/** text rects whose default-adjust formula pins on the aspect ratio */
function pinnedTextInsets(
  prst: string,
  w: number,
  h: number,
): { l: number; t: number; r: number; b: number } | null {
  const ss = Math.min(w, h)
  switch (prst) {
    case 'hexagon': {
      const maxAdj = (50000 * w) / ss
      const a = Math.min(25000, maxAdj)
      const q1 = -maxAdj / 2
      const q2 = a + q1
      const q6 = (a + (q2 > 0 ? q1 : 0)) / q1
      const q8 = (q2 > 0 ? 4 : 2) - q6 * (q2 > 0 ? 3 : 2)
      return { l: (w * q8) / 24, t: (h * q8) / 24, r: (w * q8) / 24, b: (h * q8) / 24 }
    }
    case 'parallelogram': {
      const maxAdj = (100000 * w) / ss
      const q2 = (1 + (5 * Math.min(25000, maxAdj)) / maxAdj) / 12
      return { l: q2 * w, t: q2 * h, r: q2 * w, b: q2 * h }
    }
    case 'trapezoid': {
      const maxAdj = (50000 * w) / ss
      const f = Math.min(25000, maxAdj) / maxAdj
      return { l: (w / 3) * f, t: (h / 3) * f, r: (w / 3) * f, b: 0 }
    }
    case 'plus': {
      const x1 = ss / 4
      return w > h ? { l: 0, t: x1, r: 0, b: x1 } : { l: x1, t: 0, r: x1, b: 0 }
    }
    case 'chevron': {
      const x1 = (ss * Math.min(50000, (100000 * w) / ss)) / 100000
      const inset = w - 2 * x1 > 0 ? x1 : 0
      return { l: inset, t: 0, r: inset, b: 0 }
    }
    case 'corner': {
      const x1 = (ss * Math.min(50000, (100000 * w) / ss)) / 100000
      const dy1 = (ss * Math.min(50000, (100000 * h) / ss)) / 100000
      return w > h ? { l: 0, t: h - dy1, r: 0, b: 0 } : { l: 0, t: 0, r: w - x1, b: 0 }
    }
    default:
      return null
  }
}

/** Geometry text-rect insets (px) inside a w×h preset shape; Word keeps the
 *  text inside this rect, bodyPr insets apply within it. Null = the full box.
 *  Document geometry, not chrome — never themed. */
export function shapeTextInsetsPx(
  prst: string,
  w: number,
  h: number,
): { l: number; t: number; r: number; b: number } | null {
  if (!(w > 0) || !(h > 0)) return null
  const coef = TEXT_RECT_INSETS[prst]
  if (!coef) return pinnedTextInsets(prst, w, h)
  const ss = Math.min(w, h)
  const at = ([cw, ch, cs]: InsetCoef) => Math.max(0, cw * w + ch * h + cs * ss)
  return { l: at(coef[0]), t: at(coef[1]), r: at(coef[2]), b: at(coef[3]) }
}
