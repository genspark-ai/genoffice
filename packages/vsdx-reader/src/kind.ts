import type { GeometrySection } from './sheet'
import type { VisioShapeKind } from './types'

const NAME_KINDS: [RegExp, VisioShapeKind][] = [
  [/swimlane|functional band|^pool ?\/ ?lane$/, 'swimlane'],
  [/container/, 'container'],
  [/decision|diamond/, 'diamond'],
  [/terminator|start\/end|start-end/, 'terminator'],
  [/database|data ?store|cylinder|direct data/, 'cylinder'],
  [/^data$|parallelogram|input\/output/, 'parallelogram'],
  [/document/, 'document'],
  [/hexagon|preparation/, 'hexagon'],
  [/triangle/, 'triangle'],
  [/cloud/, 'cloud'],
  [/rounded/, 'roundedRectangle'],
  [/ellipse|circle|oval/, 'ellipse'],
  [/process|rectangle|square|\bbox\b/, 'rectangle'],
]

export function kindFromName(nameU: string): VisioShapeKind | null {
  // Visio suffixes repeated masters: "Decision.12".
  const name = nameU
    .replace(/\.\d+$/, '')
    .trim()
    .toLowerCase()
  if (name === '') return null
  for (const [pattern, kind] of NAME_KINDS) {
    if (pattern.test(name)) return kind
  }
  return null
}

export interface LocalPath {
  points: { x: number; y: number }[]
  hasEllipse: boolean
  curved: boolean
  linear: boolean
}

const RELATIVE_ROWS = new Set([
  'RelMoveTo',
  'RelLineTo',
  'RelCubBezTo',
  'RelQuadBezTo',
  'RelEllipticalArcTo',
])
const CURVE_ROWS = new Set([
  'EllipticalArcTo',
  'NURBSTo',
  'SplineStart',
  'SplineKnot',
  'RelCubBezTo',
  'RelQuadBezTo',
  'RelEllipticalArcTo',
])
const LINEAR_ROWS = new Set(['MoveTo', 'LineTo', 'RelMoveTo', 'RelLineTo'])
const POINT_ROWS = new Set([
  'MoveTo',
  'LineTo',
  'ArcTo',
  'PolylineTo',
  ...RELATIVE_ROWS,
  ...CURVE_ROWS,
])

export function localPath(
  section: GeometrySection,
  width: number,
  height: number,
  num: (raw: string | undefined, fallback: number) => number,
): LocalPath {
  const path: LocalPath = { points: [], hasEllipse: false, curved: false, linear: true }
  for (const row of section.rows) {
    if (row.type === 'Ellipse') {
      path.hasEllipse = true
      continue
    }
    if (!POINT_ROWS.has(row.type)) continue
    const relative = RELATIVE_ROWS.has(row.type)
    const x = num(row.cells.get('X'), 0) * (relative ? width : 1)
    const y = num(row.cells.get('Y'), 0) * (relative ? height : 1)
    const bowed = row.type === 'ArcTo' && num(row.cells.get('A'), 0) !== 0
    if (CURVE_ROWS.has(row.type) || bowed) path.curved = true
    if (!LINEAR_ROWS.has(row.type)) path.linear = false
    path.points.push({ x, y })
  }
  return path
}

const near = (a: number, b: number): boolean => Math.abs(a - b) < 0.02
const onEdge = (a: number): boolean => near(a, 0) || near(a, 1)

export function kindFromGeometry(
  path: LocalPath,
  width: number,
  height: number,
  rounding: number,
): VisioShapeKind | null {
  if (path.hasEllipse) return 'ellipse'
  if (width === 0 || height === 0) return null
  const all = path.points.map((p) => ({ u: p.x / width, v: p.y / height }))
  const vertices = all.filter((p, i) => {
    const previous = all[i === 0 ? all.length - 1 : i - 1]
    return all.length === 1 || !(near(p.u, previous.u) && near(p.v, previous.v))
  })
  const corners = vertices.every((p) => onEdge(p.u) && onEdge(p.v))
  const midpoints = vertices.every(
    (p) => (near(p.u, 0.5) && onEdge(p.v)) || (near(p.v, 0.5) && onEdge(p.u)),
  )
  if (path.linear) {
    if (vertices.length === 4 && corners) return rounding > 0 ? 'roundedRectangle' : 'rectangle'
    if (vertices.length === 4 && midpoints) return 'diamond'
    if (vertices.length === 4 && vertices.every((p) => onEdge(p.v))) return 'parallelogram'
    if (vertices.length === 3) return 'triangle'
    if (vertices.length === 6) return 'hexagon'
    return null
  }
  if (path.curved && vertices.length >= 2 && vertices.length <= 4 && midpoints) return 'ellipse'
  const onBorder = vertices.every((p) => onEdge(p.u) || onEdge(p.v))
  if (vertices.length === 8 && onBorder && !corners) return 'roundedRectangle'
  return null
}
