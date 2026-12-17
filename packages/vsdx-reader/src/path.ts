import type { GeometrySection } from './sheet'

/** `M x y`, `L x y`, `C x1 y1 x2 y2 x y` or `Z`, in the shape's local inches. */
export type Segment = ['M' | 'L', number, number] | ['C', ...number[]] | ['Z']

type Num = (raw: string | undefined, fallback: number) => number
type Pt = [number, number]

const QUARTER = Math.PI / 2

// A circular arc in a space `map` carries back to the shape, as cubics of at most a quarter turn.
function arc(
  out: Segment[],
  centre: Pt,
  radius: number,
  from: number,
  sweep: number,
  map: (p: Pt) => Pt,
): void {
  const pieces = Math.max(1, Math.ceil(Math.abs(sweep) / QUARTER - 1e-9))
  const step = sweep / pieces
  const k = (4 / 3) * Math.tan(step / 4)
  for (let i = 0; i < pieces; i++) {
    const a = from + i * step
    const b = a + step
    const p = (angle: number, tangent: number): Pt =>
      map([
        centre[0] + radius * (Math.cos(angle) - tangent * Math.sin(angle)),
        centre[1] + radius * (Math.sin(angle) + tangent * Math.cos(angle)),
      ])
    out.push(['C', ...p(a, k), ...p(b, -k), ...p(b, 0)])
  }
}

// The arc from `start` to `end` that passes through `via`.
function arcThrough(out: Segment[], start: Pt, via: Pt, end: Pt, map: (p: Pt) => Pt): boolean {
  const [ax, ay] = start
  const [bx, by] = via
  const [cx, cy] = end
  const d = 2 * (ax * (by - cy) + bx * (cy - ay) + cx * (ay - by))
  if (Math.abs(d) < 1e-9) return false
  const a2 = ax * ax + ay * ay
  const b2 = bx * bx + by * by
  const c2 = cx * cx + cy * cy
  const centre: Pt = [
    (a2 * (by - cy) + b2 * (cy - ay) + c2 * (ay - by)) / d,
    (a2 * (cx - bx) + b2 * (ax - cx) + c2 * (bx - ax)) / d,
  ]
  const radius = Math.hypot(ax - centre[0], ay - centre[1])
  if (!(radius < 1e6)) return false
  const angle = (p: Pt): number => Math.atan2(p[1] - centre[1], p[0] - centre[0])
  const turn = (value: number): number => ((value % (2 * Math.PI)) + 2 * Math.PI) % (2 * Math.PI)
  const from = angle(start)
  const toVia = turn(angle(via) - from)
  const toEnd = turn(angle(end) - from)
  const sweep = toVia <= toEnd ? toEnd : toEnd - 2 * Math.PI
  arc(out, centre, radius, from, sweep, map)
  return true
}

function listed(formula: string | undefined, name: string): number[] | null {
  const match = new RegExp(`^\\s*${name}\\((.*)\\)\\s*$`, 'i').exec(formula ?? '')
  if (!match) return null
  const values = match[1].split(',').map((value) => Number(value))
  return values.every((value) => Number.isFinite(value)) ? values : null
}

/** The outline one Geometry section draws; arcs become cubics so any transform can apply. */
export function sectionPath(
  section: GeometrySection,
  width: number,
  height: number,
  num: Num,
): Segment[] {
  const out: Segment[] = []
  let at: Pt = [0, 0]
  let start: Pt = [0, 0]
  const same = (p: Pt, q: Pt): boolean =>
    Math.abs(p[0] - q[0]) < 1e-6 && Math.abs(p[1] - q[1]) < 1e-6
  const identity = (p: Pt): Pt => p
  const lineTo = (to: Pt): void => {
    out.push(['L', ...to])
    at = to
  }
  for (const row of section.rows) {
    const cell = (name: string): number => num(row.cells.get(name), 0)
    const relative = row.type.startsWith('Rel')
    const sx = relative ? width : 1
    const sy = relative ? height : 1
    const to: Pt = [cell('X') * sx, cell('Y') * sy]
    switch (row.type) {
      case 'MoveTo':
      case 'RelMoveTo':
        out.push(['M', ...to])
        at = start = to
        break
      case 'LineTo':
      case 'RelLineTo':
      case 'SplineStart':
      case 'SplineKnot':
        lineTo(to)
        break
      case 'ArcTo': {
        const bow = cell('A')
        const chord = Math.hypot(to[0] - at[0], to[1] - at[1])
        const via: Pt = [
          (at[0] + to[0]) / 2 + (bow * (to[1] - at[1])) / (chord || 1),
          (at[1] + to[1]) / 2 - (bow * (to[0] - at[0])) / (chord || 1),
        ]
        if (bow === 0 || chord === 0 || !arcThrough(out, at, via, to, identity)) lineTo(to)
        at = to
        break
      }
      case 'EllipticalArcTo':
      case 'RelEllipticalArcTo': {
        const via: Pt = [cell('A') * sx, cell('B') * sy]
        const tilt = cell('C')
        const ratio = cell('D') || 1
        const cos = Math.cos(tilt)
        const sin = Math.sin(tilt)
        // Turn the ellipse upright and squeeze its long axis: what is left is a circle.
        const flat = ([x, y]: Pt): Pt => [(x * cos + y * sin) / ratio, -x * sin + y * cos]
        const back = ([x, y]: Pt): Pt => [x * ratio * cos - y * sin, x * ratio * sin + y * cos]
        if (!arcThrough(out, flat(at), flat(via), flat(to), back)) lineTo(to)
        at = to
        break
      }
      case 'RelCubBezTo':
        out.push(['C', cell('A') * sx, cell('B') * sy, cell('C') * sx, cell('D') * sy, ...to])
        at = to
        break
      case 'RelQuadBezTo': {
        const control: Pt = [cell('A') * sx, cell('B') * sy]
        const third = (p: Pt): Pt => [
          p[0] + (2 / 3) * (control[0] - p[0]),
          p[1] + (2 / 3) * (control[1] - p[1]),
        ]
        out.push(['C', ...third(at), ...third(to), ...to])
        at = to
        break
      }
      case 'PolylineTo': {
        const values = listed(row.cells.get('A'), 'POLYLINE')
        if (values && values.length >= 2) {
          const px = values[0] === 0 ? width : 1
          const py = values[1] === 0 ? height : 1
          for (let i = 2; i + 1 < values.length; i += 2)
            lineTo([values[i] * px, values[i + 1] * py])
        }
        lineTo(to)
        break
      }
      case 'NURBSTo': {
        const values = listed(row.cells.get('E'), 'NURBS')
        const points: Pt[] = []
        if (values && values.length >= 4) {
          const px = values[2] === 0 ? width : 1
          const py = values[3] === 0 ? height : 1
          for (let i = 4; i + 3 < values.length; i += 4) {
            points.push([values[i] * px, values[i + 1] * py])
          }
        }
        if (points.length === 2) out.push(['C', ...points[0], ...points[1], ...to])
        else {
          for (const point of points) out.push(['L', ...point])
          out.push(['L', ...to])
        }
        at = to
        break
      }
      case 'Ellipse': {
        const centre: Pt = [cell('X'), cell('Y')]
        const u: Pt = [cell('A') - centre[0], cell('B') - centre[1]]
        const v: Pt = [cell('C') - centre[0], cell('D') - centre[1]]
        out.push(['M', centre[0] + u[0], centre[1] + u[1]])
        arc(out, [0, 0], 1, 0, 2 * Math.PI, ([x, y]) => [
          centre[0] + u[0] * x + v[0] * y,
          centre[1] + u[1] * x + v[1] * y,
        ])
        out.push(['Z'])
        at = start = [centre[0] + u[0], centre[1] + u[1]]
        break
      }
      default:
        break
    }
    if (row.type !== 'MoveTo' && row.type !== 'RelMoveTo' && row.type !== 'Ellipse') {
      if (out.length > 1 && same(at, start) && out[out.length - 1][0] !== 'Z') out.push(['Z'])
    }
  }
  return out
}
