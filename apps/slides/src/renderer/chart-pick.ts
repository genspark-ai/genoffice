/**
 * Picking inside a selected chart, as PowerPoint does: a click on a data mark picks its
 * series, a click on a mark of the series already picked picks that one point.
 */
import type { ChartPick, ChartRenderNode } from '@genoffice/pptx-render'
import type { EditChartOp } from '../shared/ipc'

export interface ChartSelection {
  sourceId: string
  /** Data row, as the chart data lists its series */
  row: number
  /** Absent while the whole series is picked */
  pt?: number
}

// how far from a thin line or a small marker a click still picks it
const REACH = 4

function inPolygon(poly: number[], x: number, y: number): boolean {
  let inside = false
  for (let i = 0, j = poly.length - 2; i < poly.length; j = i, i += 2) {
    const [xi, yi, xj, yj] = [poly[i]!, poly[i + 1]!, poly[j]!, poly[j + 1]!]
    if (yi > y !== yj > y && x < ((xj - xi) * (y - yi)) / (yj - yi) + xi) inside = !inside
  }
  return inside
}

function contains(mark: ChartPick, x: number, y: number): boolean {
  if ('w' in mark) return x >= mark.x && x <= mark.x + mark.w && y >= mark.y && y <= mark.y + mark.h
  if ('poly' in mark) return inPolygon(mark.poly, x, y)
  if ('px' in mark) return Math.hypot(x - mark.px, y - mark.py) <= Math.max(mark.r, REACH)
  if ('tol' in mark) {
    const dx = mark.x2 - mark.x1
    const dy = mark.y2 - mark.y1
    const t = Math.min(
      1,
      Math.max(0, ((x - mark.x1) * dx + (y - mark.y1) * dy) / (dx * dx + dy * dy || 1)),
    )
    return Math.hypot(x - mark.x1 - t * dx, y - mark.y1 - t * dy) <= Math.max(mark.tol / 2, REACH)
  }
  const r = Math.hypot(x - mark.cx, y - mark.cy)
  if (r < mark.innerR || r > mark.outerR) return false
  const deg = (Math.atan2(y - mark.cy, x - mark.cx) * 180) / Math.PI
  return (((deg - mark.startDeg) % 360) + 360) % 360 <= mark.sweepDeg
}

/** The mark under a point given in the chart box's own coordinates; the one drawn last wins */
export function chartPickAt(chart: ChartRenderNode, x: number, y: number): ChartPick | null {
  const marks = chart.picks ?? []
  for (let i = marks.length - 1; i >= 0; i--) if (contains(marks[i]!, x, y)) return marks[i]!
  return null
}

export function nextChartSelection(
  prev: ChartSelection | null,
  sourceId: string,
  hit: ChartPick | null,
): ChartSelection | null {
  if (!hit) return null
  return prev?.sourceId === sourceId && prev.row === hit.row
    ? { sourceId, row: hit.row, pt: hit.pt }
    : { sourceId, row: hit.row }
}

export function pickedMarks(chart: ChartRenderNode, sel: ChartSelection): ChartPick[] {
  return (chart.picks ?? []).filter((m) => m.row === sel.row && (sel.pt == null || m.pt === sel.pt))
}

/** Whether a fill can colour what is picked: some marks take one for their series only, some none */
export function pickTakesFill(chart: ChartRenderNode, sel: ChartSelection): boolean {
  return pickedMarks(chart, sel).some(
    (m) => m.fill !== 'none' && (sel.pt == null || m.fill !== 'series'),
  )
}

/**
 * Where the handles of a picked mark sit: a bar's corners, a wedge's arc ends and inner tip,
 * a data point itself, a bubble's four sides. The line or area between points carries none.
 */
export function pickHandles(mark: ChartPick): Array<{ x: number; y: number }> {
  if ('poly' in mark || 'tol' in mark) return []
  if ('px' in mark) {
    if (mark.r <= 2 * REACH) return [{ x: mark.px, y: mark.py }]
    return [
      { x: mark.px, y: mark.py - mark.r },
      { x: mark.px + mark.r, y: mark.py },
      { x: mark.px, y: mark.py + mark.r },
      { x: mark.px - mark.r, y: mark.py },
    ]
  }
  if ('w' in mark)
    return [
      { x: mark.x, y: mark.y },
      { x: mark.x + mark.w, y: mark.y },
      { x: mark.x, y: mark.y + mark.h },
      { x: mark.x + mark.w, y: mark.y + mark.h },
    ]
  const at = (deg: number, r: number) => ({
    x: mark.cx + Math.cos((deg * Math.PI) / 180) * r,
    y: mark.cy + Math.sin((deg * Math.PI) / 180) * r,
  })
  const end = mark.startDeg + mark.sweepDeg
  return [
    at(mark.startDeg, mark.outerR),
    at(mark.startDeg + mark.sweepDeg / 2, mark.outerR),
    at(end, mark.outerR),
    at(mark.startDeg + mark.sweepDeg / 2, mark.innerR),
  ]
}

/**
 * The chart edit that fills the picked marks with one colour. A picked point takes its own
 * colour; a picked series takes a series colour, except in a pie, whose slices are points.
 */
export function recolorPickOp(
  sel: ChartSelection,
  data: { kind: string; series: Array<{ values: number[] }> },
  color: string,
): Pick<EditChartOp, 'pointColors' | 'seriesColors'> {
  if (sel.pt != null) return { pointColors: { [sel.row]: { [sel.pt]: color } } }
  if (data.kind !== 'pie') return { seriesColors: { [sel.row]: color } }
  const points = data.series[sel.row]?.values ?? []
  return { pointColors: { [sel.row]: Object.fromEntries(points.map((_, pt) => [pt, color])) } }
}
