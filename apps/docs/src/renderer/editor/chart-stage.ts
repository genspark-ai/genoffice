/**
 * A 3-D chart drawn on the stage the presentation side builds (walls, floor, solids seen
 * through the chart's c:view3D), so both apps draw one geometry. The colours are the
 * document's own and stay as authored.
 */
import type { ChartDisplay } from '@genoffice/docx-engine'
import { buildChartNode, dressChartNode } from '../../../../../packages/pptx-render/src/build-chart'
import {
  HeuristicMetrics,
  type FontMetrics,
  type FontMetricsProvider,
  type RunStyle,
} from '../../../../../packages/pptx-render/src/metrics'
import type {
  ChartRenderNode,
  RenderFill,
} from '../../../../../packages/pptx-render/src/render-tree'
import { darkPageColor } from './dark-page'
import { cssFontFamily } from '../text-layout/font-rules/css-chains'

const SVG_NS = 'http://www.w3.org/2000/svg'

type Stage = NonNullable<ChartDisplay['stage']>

function canvasContext(): CanvasRenderingContext2D | null {
  try {
    return document.createElement('canvas').getContext('2d')
  } catch {
    return null
  }
}

/** widths as the browser sets the text, so a label sits where the builder placed it */
class CanvasMetrics implements FontMetricsProvider {
  private readonly fallback = new HeuristicMetrics()
  private readonly ctx = canvasContext()

  /** the face a text without one of its own is measured and drawn in */
  constructor(private readonly face: string) {}

  private use(style: RunStyle): CanvasRenderingContext2D | null {
    if (!this.ctx) return null
    this.ctx.font =
      `${style.italic ? 'italic ' : ''}${style.bold ? '700 ' : ''}` +
      `${style.fontSizePx}px ${cssFontFamily(style.fontFamily || this.face)}`
    return this.ctx
  }

  measure(text: string, style: RunStyle): number {
    const ctx = this.use(style)
    const width = ctx?.measureText(text).width
    return typeof width === 'number' && Number.isFinite(width)
      ? width
      : this.fallback.measure(text, style)
  }

  metrics(style: RunStyle): FontMetrics {
    const box = this.use(style)?.measureText('Hg')
    const ascent = box?.fontBoundingBoxAscent
    const descent = box?.fontBoundingBoxDescent
    if (!(ascent! > 0) || !(descent! >= 0)) return this.fallback.metrics(style)
    return { ascent: ascent!, descent: descent!, lineHeight: ascent! + descent! }
  }
}

/**
 * The stage with the data the document shows now: cell edits land on the display model.
 * The two readers agree on the order of the data (chartStageOf), not on how a category
 * reads (a date keeps its number format on the stage), so only an edited one is taken.
 */
function liveStage(chart: ChartDisplay, stage: Stage): Stage | null {
  const { title: _title, titleOverlay: _overlay, ...rest } = stage
  const read = chart.stageCategories
  // rows or columns were added or taken out: the stage was laid out for other data
  if (
    stage.series.length !== chart.series.length ||
    stage.categories.length !== chart.categories.length ||
    (read && read.length !== chart.categories.length) ||
    stage.series.some((ser, i) => ser.values.length !== chart.series[i].values.length)
  )
    return null
  return {
    ...rest,
    categories: stage.categories.map((cat, i) =>
      read && chart.categories[i] !== undefined && chart.categories[i] !== read[i]
        ? chart.categories[i]
        : cat,
    ),
    series: stage.series.map((ser, i) => {
      const live = chart.series[i]
      return {
        ...ser,
        values: live.values,
        ...(live.name !== undefined ? { name: live.name } : {}),
      }
    }),
  }
}

function el(parent: Element, tag: string, attrs: Record<string, string | number | undefined>) {
  const node = document.createElementNS(SVG_NS, tag)
  for (const [key, value] of Object.entries(attrs))
    if (value !== undefined) node.setAttribute(key, String(value))
  parent.appendChild(node)
  return node
}

const R = (v: number) => Math.round(v * 100) / 100

function polylineD(points: number[], closed: boolean): string {
  let d = ''
  for (let i = 0; i + 1 < points.length; i += 2)
    d += `${i === 0 ? 'M' : 'L'}${R(points[i])} ${R(points[i + 1])}`
  return closed ? `${d}Z` : d
}

function wedgeD(
  cx: number,
  cy: number,
  innerR: number,
  outerR: number,
  startDeg: number,
  sweepDeg: number,
): string {
  const at = (r: number, deg: number) => {
    const rad = (deg * Math.PI) / 180
    return `${R(cx + r * Math.cos(rad))} ${R(cy + r * Math.sin(rad))}`
  }
  const sweep = Math.min(Math.max(sweepDeg, 0), 359.99)
  const large = sweep > 180 ? 1 : 0
  const end = startDeg + sweep
  if (innerR <= 0)
    return `M${R(cx)} ${R(cy)}L${at(outerR, startDeg)}A${R(outerR)} ${R(outerR)} 0 ${large} 1 ${at(outerR, end)}Z`
  return (
    `M${at(outerR, startDeg)}A${R(outerR)} ${R(outerR)} 0 ${large} 1 ${at(outerR, end)}` +
    `L${at(innerR, end)}A${R(innerR)} ${R(innerR)} 0 ${large} 0 ${at(innerR, startDeg)}Z`
  )
}

let gradientIds = 0

/** an SVG paint for a chart-area or plot-area fill; a gradient is defined on the spot */
function paintOf(svg: SVGElement, fill: RenderFill | undefined): string | undefined {
  if (!fill || fill.kind === 'none') return undefined
  if (fill.kind === 'solid') return fill.color
  if (fill.kind !== 'gradient') return undefined
  const id = `doc-chart-grad-${++gradientIds}`
  const rad = (fill.angleDeg * Math.PI) / 180
  const grad = fill.radial
    ? el(svg, 'radialGradient', {
        id,
        cx: fill.center?.x ?? 0.5,
        cy: fill.center?.y ?? 0.5,
        r: 0.71,
      })
    : el(svg, 'linearGradient', {
        id,
        x1: R(0.5 - Math.cos(rad) / 2),
        y1: R(0.5 - Math.sin(rad) / 2),
        x2: R(0.5 + Math.cos(rad) / 2),
        y2: R(0.5 + Math.sin(rad) / 2),
      })
  for (const stop of fill.stops) el(grad, 'stop', { offset: stop.pos, 'stop-color': stop.color })
  return `url(#${id})`
}

const HEX = /^#[0-9a-f]{6}$/i
/** a colour of the paper or the ink with its dark-page twin: the remap is display only */
const twinned = (prop: 'fill' | 'stroke', color: string | undefined): string | undefined =>
  color && HEX.test(color) ? `${prop}:${color};--dk-${prop}:${darkPageColor(color)}` : undefined

function emit(svg: SVGElement, node: ChartRenderNode, face: string): void {
  const bg = paintOf(svg, node.bgFill)
  // the frame around title and plot draws the chart border; the fill stays inside it
  const edge = node.border ? 1 : 0
  if (bg)
    el(svg, 'rect', {
      x: edge,
      width: node.box.w - 2 * edge,
      height: node.box.h - edge,
      fill: bg,
      style: twinned('fill', bg),
    })
  const plot = node.plotRect
  if (plot) {
    const fill = paintOf(svg, plot.fill)
    el(svg, 'rect', {
      x: R(plot.x),
      y: R(plot.y),
      width: R(plot.w),
      height: R(plot.h),
      fill: fill ?? 'none',
      stroke: plot.borderColor,
      'stroke-width': plot.borderColor ? (plot.borderWidthPx ?? 1) : undefined,
      style: twinned('fill', fill),
    })
  }
  for (const w of node.wedges ?? [])
    el(svg, 'path', {
      d: wedgeD(w.cx, w.cy, w.innerR, w.outerR, w.startDeg, w.sweepDeg),
      fill: w.noFill ? 'none' : w.color,
      stroke: w.strokeWidthPx === 0 ? undefined : (w.stroke ?? '#ffffff'),
      'stroke-width': w.strokeWidthPx === 0 ? undefined : (w.strokeWidthPx ?? 1),
    })
  for (const g of node.gridLines)
    el(svg, 'line', {
      x1: R(g.x1),
      y1: R(g.y1),
      x2: R(g.x2),
      y2: R(g.y2),
      stroke: g.color,
      style: twinned('stroke', g.color),
      'stroke-width': g.widthPx ?? 1,
      'stroke-dasharray': g.dash?.length ? g.dash.map(R).join(' ') : undefined,
    })
  for (const a of node.axisLines)
    el(svg, 'line', {
      x1: R(a.x1),
      y1: R(a.y1),
      x2: R(a.x2),
      y2: R(a.y2),
      stroke: a.color,
      style: twinned('stroke', a.color),
      'stroke-width': a.widthPx,
    })
  for (const p of node.paths ?? [])
    el(svg, 'path', {
      d: p.d,
      fill: p.fill,
      stroke: p.stroke,
      'stroke-width': p.stroke ? (p.strokeWidthPx ?? 1) : undefined,
      transform: p.dy ? `translate(0 ${R(p.dy)})` : undefined,
    })
  for (const b of node.bars)
    el(svg, 'rect', { x: R(b.x), y: R(b.y), width: R(b.w), height: R(b.h), fill: b.color })
  for (const p of node.polylines)
    el(svg, 'path', {
      d: polylineD(p.points, !!p.closed),
      fill: p.fill ?? 'none',
      stroke: p.color,
      'stroke-width': p.widthPx,
      'stroke-linecap': 'round',
      'stroke-linejoin': 'round',
      'stroke-dasharray': p.dash?.length ? p.dash.map(R).join(' ') : undefined,
    })
  for (const m of node.markers)
    el(svg, 'circle', { cx: R(m.x), cy: R(m.y), r: R(m.r), fill: m.color })
  for (const s of node.swatches)
    el(svg, 'rect', { x: R(s.x), y: R(s.y), width: R(s.w), height: R(s.h), fill: s.color })
  for (const l of node.labels) {
    if (l.fill || l.stroke)
      el(svg, 'rect', {
        x: R(l.x - l.fontSizePx * 0.3),
        y: R(l.y - l.fontSizePx * 0.1),
        width: R((l.w ?? 0) + l.fontSizePx * 0.6),
        height: R(l.fontSizePx * 1.35),
        fill: l.fill ?? 'none',
        stroke: l.stroke,
      })
    const text = el(svg, 'text', {
      x: R(l.x),
      y: R(l.y + l.fontSizePx / 2),
      'dominant-baseline': 'central',
      'font-family': cssFontFamily(l.fontFamily || face),
      'font-size': R(l.fontSizePx),
      'font-weight': l.bold ? 700 : undefined,
      'font-style': l.italic ? 'italic' : undefined,
      'letter-spacing': l.letterSpacingPx ? R(l.letterSpacingPx) : undefined,
      fill: l.color,
      style: twinned('fill', l.color),
      transform: l.rotationDeg ? `rotate(${R(l.rotationDeg)} ${R(l.x)} ${R(l.y)})` : undefined,
    })
    text.setAttribute('direction', 'ltr')
    text.textContent = l.text
  }
}

// what a chart text without a face of its own is set in
const STAGE_FACE = 'Calibri'

/**
 * Draws a 3-D chart on its stage. False when the chart has none or the stage cannot be
 * built, and the caller draws the flat chart instead.
 */
export function drawChartStage(
  svg: SVGElement,
  chart: ChartDisplay,
  width: number,
  height: number,
): boolean {
  if (!chart.stage) return false
  const box = {
    x: 0,
    y: 0,
    w: width,
    h: height,
    rotationDeg: 0,
    flipH: false,
    flipV: false,
    centerX: width / 2,
    centerY: height / 2,
  }
  const vp = { widthPx: width, heightPx: height, scale: 1 }
  const drawn = document.createElementNS(SVG_NS, 'g')
  try {
    const stage = liveStage(chart, chart.stage)
    if (!stage) return false
    const face = stage.fontFamily || STAGE_FACE
    const node = buildChartNode('chart', 'chart', stage, box, vp, new CanvasMetrics(face))
    if (!node) return false
    dressChartNode(node, stage, box, vp)
    emit(drawn as SVGElement, node, face)
  } catch {
    return false
  }
  svg.classList.add('doc-chart-stage')
  svg.appendChild(drawn)
  return true
}
