export type PathSegment = ['M' | 'L', number, number] | ['C', ...number[]] | ['Z']

const ARGS: Record<string, number> = { M: 2, L: 2, H: 1, V: 1, C: 6, S: 4, Q: 4, T: 2, A: 7, Z: 0 }

// An SVG arc from `from` as cubics of at most a quarter turn.
function arc(
  out: PathSegment[],
  from: [number, number],
  rx: number,
  ry: number,
  tilt: number,
  large: boolean,
  sweep: boolean,
  to: [number, number],
): void {
  rx = Math.abs(rx)
  ry = Math.abs(ry)
  if (rx === 0 || ry === 0) {
    out.push(['L', ...to])
    return
  }
  const cos = Math.cos(tilt)
  const sin = Math.sin(tilt)
  const dx = (from[0] - to[0]) / 2
  const dy = (from[1] - to[1]) / 2
  const x1 = cos * dx + sin * dy
  const y1 = -sin * dx + cos * dy
  const stretch = Math.sqrt((x1 * x1) / (rx * rx) + (y1 * y1) / (ry * ry))
  if (stretch > 1) {
    rx *= stretch
    ry *= stretch
  }
  const top = rx * rx * ry * ry - rx * rx * y1 * y1 - ry * ry * x1 * x1
  const bottom = rx * rx * y1 * y1 + ry * ry * x1 * x1
  const k = (large === sweep ? -1 : 1) * Math.sqrt(Math.max(0, top) / (bottom || 1))
  const cx1 = (k * rx * y1) / ry
  const cy1 = (-k * ry * x1) / rx
  const cx = cos * cx1 - sin * cy1 + (from[0] + to[0]) / 2
  const cy = sin * cx1 + cos * cy1 + (from[1] + to[1]) / 2
  const start = Math.atan2((y1 - cy1) / ry, (x1 - cx1) / rx)
  let turn = Math.atan2((-y1 - cy1) / ry, (-x1 - cx1) / rx) - start
  if (sweep && turn < 0) turn += 2 * Math.PI
  if (!sweep && turn > 0) turn -= 2 * Math.PI
  const pieces = Math.max(1, Math.ceil(Math.abs(turn) / (Math.PI / 2) - 1e-9))
  const step = turn / pieces
  const handle = (4 / 3) * Math.tan(step / 4)
  const at = (angle: number, tangent: number): [number, number] => {
    const x = rx * (Math.cos(angle) - tangent * Math.sin(angle))
    const y = ry * (Math.sin(angle) + tangent * Math.cos(angle))
    return [cx + cos * x - sin * y, cy + sin * x + cos * y]
  }
  for (let i = 0; i < pieces; i++) {
    const a = start + i * step
    const b = a + step
    out.push(['C', ...at(a, handle), ...at(b, -handle), ...(i === pieces - 1 ? to : at(b, 0))])
  }
}

/** An SVG path as absolute moves, lines, cubics and closes. */
export function svgPath(d: string): PathSegment[] {
  const out: PathSegment[] = []
  const tokens = d.match(/[a-zA-Z]|[-+]?(?:\d*\.\d+|\d+\.?)(?:e[-+]?\d+)?/gi) ?? []
  let at: [number, number] = [0, 0]
  let start: [number, number] = [0, 0]
  // the control point a smooth curve mirrors, when the segment before was a curve of its kind
  let cubic: [number, number] | undefined
  let quad: [number, number] | undefined
  let command = ''
  let i = 0
  while (i < tokens.length) {
    if (/^[a-zA-Z]$/.test(tokens[i])) command = tokens[i++]
    const name = command.toUpperCase()
    const count = ARGS[name]
    if (count === undefined) return out
    const values = tokens.slice(i, i + count).map(Number)
    if (values.length < count || values.some((value) => !Number.isFinite(value))) return out
    i += count
    const relative = command !== name
    const point = (x: number, y: number): [number, number] =>
      relative ? [at[0] + x, at[1] + y] : [x, y]
    let nextCubic: [number, number] | undefined
    let nextQuad: [number, number] | undefined
    const quadTo = (control: [number, number], to: [number, number]): void => {
      const third = (p: [number, number]): [number, number] => [
        p[0] + (2 / 3) * (control[0] - p[0]),
        p[1] + (2 / 3) * (control[1] - p[1]),
      ]
      out.push(['C', ...third(at), ...third(to), ...to])
      nextQuad = control
      at = to
    }
    switch (name) {
      case 'M':
        at = start = point(values[0], values[1])
        out.push(['M', ...at])
        // further pairs after a move are lines
        command = relative ? 'l' : 'L'
        break
      case 'L':
        at = point(values[0], values[1])
        out.push(['L', ...at])
        break
      case 'H':
        at = [relative ? at[0] + values[0] : values[0], at[1]]
        out.push(['L', ...at])
        break
      case 'V':
        at = [at[0], relative ? at[1] + values[0] : values[0]]
        out.push(['L', ...at])
        break
      case 'C': {
        const to = point(values[4], values[5])
        nextCubic = point(values[2], values[3])
        out.push(['C', ...point(values[0], values[1]), ...nextCubic, ...to])
        at = to
        break
      }
      case 'S': {
        const to = point(values[2], values[3])
        const first: [number, number] = cubic ? [2 * at[0] - cubic[0], 2 * at[1] - cubic[1]] : at
        nextCubic = point(values[0], values[1])
        out.push(['C', ...first, ...nextCubic, ...to])
        at = to
        break
      }
      case 'Q':
        quadTo(point(values[0], values[1]), point(values[2], values[3]))
        break
      case 'T':
        quadTo(quad ? [2 * at[0] - quad[0], 2 * at[1] - quad[1]] : at, point(values[0], values[1]))
        break
      case 'A': {
        const to = point(values[5], values[6])
        arc(
          out,
          at,
          values[0],
          values[1],
          (values[2] * Math.PI) / 180,
          values[3] !== 0,
          values[4] !== 0,
          to,
        )
        at = to
        break
      }
      default:
        out.push(['Z'])
        at = start
        if (i < tokens.length && !/^[a-zA-Z]$/.test(tokens[i])) return out
    }
    cubic = nextCubic
    quad = nextQuad
  }
  return out
}
