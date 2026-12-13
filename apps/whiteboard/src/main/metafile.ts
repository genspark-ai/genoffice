/** One painted piece of a metafile: a path on the unit box of the picture's frame. */
export interface MetafilePart {
  d: string
  fill: string | null
  stroke: string | null
  /** stroke width as a share of the frame's width */
  weight: number
}

type Point = [number, number]
type Box = [number, number, number, number]
type Segment = ['L', Point] | ['C', Point, Point, Point]

interface Figure {
  start: Point
  segments: Segment[]
  closed: boolean
}

interface Pen {
  color: string | null
  width: number
}

interface State {
  world: number[]
  windowOrigin: Point
  windowExtent: Point
  viewportOrigin: Point
  viewportExtent: Point
  scaled: boolean
  even: boolean
  brush: string | null
  pen: Pen
  alternate: boolean
  clockwise: boolean
  at: Point
  clip?: Box
}

const MAX_RECORDS = 20000
const MAX_POINTS = 40000
const STOCK_BRUSH = ['#ffffff', '#c0c0c0', '#808080', '#404040', '#000000', null]
// records that paint what a path cannot hold: bitmaps, regions, gradients, text runs of several
const UNDRAWN = new Set([41, 56, 71, 72, 73, 74, 77, 78, 79, 80, 81, 92, 96, 97, 114, 116, 118])

const colorOf = (value: number): string =>
  '#' +
  [value & 0xff, (value >> 8) & 0xff, (value >> 16) & 0xff]
    .map((channel) => channel.toString(16).padStart(2, '0'))
    .join('')

const unit = (value: number): string => {
  const text = value.toFixed(4).replace(/\.?0+$/, '')
  return text === '-0' ? '0' : text
}

// The figure's closed outline as corners, each curve walked in short chords.
function corners(figure: Figure): Point[] {
  const out: Point[] = [figure.start]
  for (const segment of figure.segments) {
    const from = out[out.length - 1]
    if (segment[0] === 'L') out.push(segment[1])
    else
      for (let step = 1; step <= 8; step++) {
        const t = step / 8
        const u = 1 - t
        const mix = (axis: 0 | 1) =>
          u * u * u * from[axis] +
          3 * u * u * t * segment[1][axis] +
          3 * u * t * t * segment[2][axis] +
          t * t * t * segment[3][axis]
        out.push([mix(0), mix(1)])
      }
  }
  out.push(figure.start)
  return out
}

function area(outline: Point[]): number {
  let sum = 0
  for (let index = 0; index + 1 < outline.length; index++)
    sum += outline[index][0] * outline[index + 1][1] - outline[index + 1][0] * outline[index][1]
  return sum
}

function holds(outline: Point[], [x, y]: Point): boolean {
  let inside = false
  for (let index = 0; index + 1 < outline.length; index++) {
    const from = outline[index]
    const to = outline[index + 1]
    if (
      from[1] > y !== to[1] > y &&
      x < ((to[0] - from[0]) * (y - from[1])) / (to[1] - from[1]) + from[0]
    )
      inside = !inside
  }
  return inside
}

function reversed(figure: Figure): Figure {
  const ends = [
    figure.start,
    ...figure.segments.map((segment) => segment[segment.length - 1] as Point),
  ]
  const segments = figure.segments
    .map((segment, index): Segment =>
      segment[0] === 'C' ? ['C', segment[2], segment[1], ends[index]] : ['L', ends[index]],
    )
    .reverse()
  return { start: ends[ends.length - 1], segments, closed: figure.closed }
}

const endsOf = (figure: Figure): Point[] => [
  figure.start,
  ...figure.segments.map((segment) => segment[segment.length - 1] as Point),
]

// What a clip rectangle leaves of a figure: straight strokes are cut at its edges, a figure
// wholly outside is dropped, and anything else is kept whole.
function clipped(figure: Figure, [left, top, right, bottom]: Box, filled: boolean): Figure[] {
  const all = [figure.start, ...figure.segments.flatMap((segment) => segment.slice(1) as Point[])]
  const xs = all.map((point) => point[0])
  const ys = all.map((point) => point[1])
  const [x0, x1, y0, y1] = [Math.min(...xs), Math.max(...xs), Math.min(...ys), Math.max(...ys)]
  if (x0 >= left && x1 <= right && y0 >= top && y1 <= bottom) return [figure]
  if (x1 < left || x0 > right || y1 < top || y0 > bottom) return []
  if (filled || figure.segments.some((segment) => segment[0] === 'C')) return [figure]
  const corners = endsOf(figure)
  if (figure.closed) corners.push(figure.start)
  const out: Figure[] = []
  for (let index = 0; index + 1 < corners.length; index++) {
    const [ax, ay] = corners[index]
    const [bx, by] = corners[index + 1]
    let from = 0
    let to = 1
    const cut = (run: number, room: number): boolean => {
      if (run === 0) return room >= 0
      const share = room / run
      if (run < 0) from = Math.max(from, share)
      else to = Math.min(to, share)
      return from <= to
    }
    const [dx, dy] = [bx - ax, by - ay]
    if (
      !cut(-dx, ax - left) ||
      !cut(dx, right - ax) ||
      !cut(-dy, ay - top) ||
      !cut(dy, bottom - ay)
    )
      continue
    const start: Point = [ax + dx * from, ay + dy * from]
    const end: Point = [ax + dx * to, ay + dy * to]
    const last = out[out.length - 1]
    const tail = last?.segments[last.segments.length - 1][1] as Point | undefined
    if (tail && tail[0] === start[0] && tail[1] === start[1]) last.segments.push(['L', end])
    else out.push({ start, segments: [['L', end]], closed: false })
  }
  return out
}

// Figures filled by the even-odd rule, turned so the non-zero rule fills the same ground.
function alternating(figures: Figure[]): Figure[] {
  if (figures.length < 2) return figures
  const outlines = figures.map(corners)
  return figures.map((figure, index) => {
    const depth = outlines.filter((other, at) => at !== index && holds(other, figure.start)).length
    return area(outlines[index]) > 0 === (depth % 2 === 0) ? figure : reversed(figure)
  })
}

/**
 * The drawing an EMF holds, as filled and stroked paths in painting order. Nothing comes back for
 * a metafile that is cut short or paints with bitmaps or text, which paths cannot stand in for.
 */
export function metafileParts(bytes: Uint8Array): MetafilePart[] | undefined {
  try {
    return read(bytes)
  } catch {
    return undefined
  }
}

function read(bytes: Uint8Array): MetafilePart[] | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (bytes.length < 88 || view.getUint32(0, true) !== 1 || view.getUint32(40, true) !== 0x464d4520)
    return
  const int = (at: number) => view.getInt32(at, true)
  const perMm = [int(72) / int(80), int(76) / int(84)]
  let frame = [0, 1, 2, 3].map((index) => (int(24 + index * 4) / 100) * perMm[index % 2])
  if (!frame.every(Number.isFinite) || !(frame[2] > frame[0] && frame[3] > frame[1]))
    frame = [int(8), int(12), int(16) + 1, int(20) + 1]
  const width = frame[2] - frame[0]
  const height = frame[3] - frame[1]
  if (!(width > 0 && height > 0)) return

  let state: State = {
    world: [1, 0, 0, 1, 0, 0],
    windowOrigin: [0, 0],
    windowExtent: [1, 1],
    viewportOrigin: [0, 0],
    viewportExtent: [1, 1],
    scaled: false,
    even: false,
    brush: '#ffffff',
    pen: { color: '#000000', width: 0 },
    alternate: true,
    clockwise: false,
    at: [0, 0],
  }
  const saved: State[] = []
  const objects = new Map<number, { pen: Pen } | { brush: string | null } | { pattern: true }>()
  const parts: MetafilePart[] = []
  let path: Figure[] | undefined
  let finished: Figure[] = []
  let open: Figure | undefined
  let points = 0

  const across = () => state.viewportExtent[0] / state.windowExtent[0]
  const down = () => state.viewportExtent[1] / state.windowExtent[1]
  // An isotropic mapping shrinks its viewport, for good, until both axes share the smaller scale.
  const settle = () => {
    if (!state.even) return
    const [vx, vy] = state.viewportExtent
    const [sx, sy] = [Math.abs(across()), Math.abs(down())]
    state.viewportExtent =
      sx > sy
        ? [Math.sign(vx) * Math.abs(state.windowExtent[0]) * sy, vy]
        : [vx, Math.sign(vy) * Math.abs(state.windowExtent[1]) * sx]
  }
  // extents only count in the scaled modes
  const extent = (window: boolean, x: number, y: number) => {
    if (!state.scaled) return
    flush()
    if (window) state.windowExtent = [x || 1, y || 1]
    else state.viewportExtent = [x || 1, y || 1]
    settle()
  }
  const place = (x: number, y: number): Point => {
    const [a, b, c, d, e, f] = state.world
    const wx = x * a + y * c + e
    const wy = x * b + y * d + f
    return [
      (wx - state.windowOrigin[0]) * across() + state.viewportOrigin[0],
      (wy - state.windowOrigin[1]) * down() + state.viewportOrigin[1],
    ]
  }
  const weight = () => {
    const [a, b, c, d] = state.world
    const scale = Math.sqrt(Math.abs((a * d - b * c) * across() * down()))
    return Math.max(1, state.pen.width * scale) / width
  }
  const paint = (given: Figure[], filled: boolean, stroked: boolean) => {
    const fill = filled ? state.brush : null
    const stroke = stroked ? state.pen.color : null
    const { clip } = state
    const figures = clip ? given.flatMap((one) => clipped(one, clip, fill !== null)) : given
    if (figures.length === 0 || (fill === null && stroke === null)) return
    const drawn = fill !== null && state.alternate ? alternating(figures) : figures
    const d = drawn
      .map((figure) => {
        const text = (point: Point) =>
          `${unit((point[0] - frame[0]) / width)} ${unit((point[1] - frame[1]) / height)}`
        return (
          'M' +
          text(figure.start) +
          figure.segments
            .map((segment) => segment[0] + (segment.slice(1) as Point[]).map(text).join(' '))
            .join('') +
          (figure.closed ? 'Z' : '')
        )
      })
      .join('')
    const last = parts[parts.length - 1]
    const part = { d, fill, stroke, weight: stroke === null ? 0 : weight() }
    if (last && last.d === d && last.fill === fill && last.stroke === stroke) return
    parts.push(part)
  }
  // a run of line-to records outside a path is one stroke
  const flush = () => {
    if (open && open.segments.length > 0) paint([open], false, true)
    open = undefined
  }
  const shape = (figures: Figure[], filled: boolean) => {
    if (path) path.push(...figures)
    else {
      flush()
      paint(figures, filled, true)
    }
  }
  const extend = (segments: Segment[]) => {
    if (segments.length === 0) return
    const target = path ?? []
    let figure = path ? target[target.length - 1] : open
    if (!figure || figure.closed) {
      figure = { start: place(...state.at), segments: [], closed: false }
      if (path) path.push(figure)
      else open = figure
    }
    figure.segments.push(...segments)
  }
  const polygon = (corners: Point[], closed: boolean): Figure => ({
    start: corners[0],
    segments: corners.slice(1).map((corner): Segment => ['L', corner]),
    closed,
  })
  const curves = (corners: Point[]): Segment[] => {
    const segments: Segment[] = []
    for (let i = 0; i + 2 < corners.length; i += 3)
      segments.push(['C', corners[i], corners[i + 1], corners[i + 2]])
    return segments
  }
  // The part of the ellipse in the box from one radial to the other, the way the device turns.
  const arc = (at: number, whole: boolean) => {
    const [left, top, right, bottom] = [int(at), int(at + 4), int(at + 8), int(at + 12)]
    const cx = (left + right) / 2
    const cy = (top + bottom) / 2
    const rx = Math.abs(right - left) / 2
    const ry = Math.abs(bottom - top) / 2
    const angle = (offset: number) =>
      Math.atan2((int(offset + 4) - cy) / (ry || 1), (int(offset) - cx) / (rx || 1))
    const from = whole ? 0 : angle(at + 16)
    let sweep = whole ? 2 * Math.PI : angle(at + 24) - from
    if (!whole) {
      if (state.clockwise && sweep <= 0) sweep += 2 * Math.PI
      if (!state.clockwise && sweep >= 0) sweep -= 2 * Math.PI
    }
    const steps = Math.max(1, Math.ceil(Math.abs(sweep) / (Math.PI / 2) - 1e-9))
    const step = sweep / steps
    const reach = (4 / 3) * Math.tan(step / 4)
    const on = (theta: number): Point => [cx + rx * Math.cos(theta), cy + ry * Math.sin(theta)]
    const segments: Segment[] = []
    for (let index = 0; index < steps; index++) {
      const a = from + step * index
      const b = a + step
      const [ax, ay] = on(a)
      const [bx, by] = on(b)
      segments.push([
        'C',
        place(ax - reach * rx * Math.sin(a), ay + reach * ry * Math.cos(a)),
        place(bx + reach * rx * Math.sin(b), by - reach * ry * Math.cos(b)),
        place(bx, by),
      ])
    }
    return { start: place(...on(from)), segments, end: on(from + sweep) }
  }

  let offset = 0
  let ended = false
  for (let count = 0; offset + 8 <= bytes.length; count++) {
    if (count > MAX_RECORDS) return
    const type = view.getUint32(offset, true)
    const size = view.getUint32(offset + 4, true)
    if (size < 8 || size % 4 !== 0 || offset + size > bytes.length) return
    const at = offset + 8
    const end = offset + size
    offset = end
    const list = (start: number, total: number, wide: boolean): Point[] => {
      const step = wide ? 8 : 4
      if (total < 0 || start + total * step > end) throw new RangeError('points past the record')
      points += total
      if (points > MAX_POINTS) throw new RangeError('too many points')
      return Array.from({ length: total }, (_, index) =>
        wide
          ? place(int(start + index * 8), int(start + index * 8 + 4))
          : place(
              view.getInt16(start + index * 4, true),
              view.getInt16(start + index * 4 + 2, true),
            ),
      )
    }
    const last = (start: number, total: number, wide: boolean): Point =>
      wide
        ? [int(start + (total - 1) * 8), int(start + (total - 1) * 8 + 4)]
        : [
            view.getInt16(start + (total - 1) * 4, true),
            view.getInt16(start + (total - 1) * 4 + 2, true),
          ]
    if (type === 14) {
      ended = true
      break
    }
    if (UNDRAWN.has(type)) return
    // a bitmap record that carries a bitmap; a pattern-only one paints nothing here
    if (type === 76 && size > 100 && view.getUint32(at + 80, true) > 0) return
    if ((type === 83 || type === 84) && view.getUint32(at + 36, true) > 0) return
    switch (type) {
      case 9:
        extent(true, int(at), int(at + 4))
        break
      case 10:
        flush()
        state.windowOrigin = [int(at), int(at + 4)]
        break
      case 11:
        extent(false, int(at), int(at + 4))
        break
      case 12:
        flush()
        state.viewportOrigin = [int(at), int(at + 4)]
        break
      case 30: {
        const corners = [place(int(at), int(at + 4)), place(int(at + 8), int(at + 12))]
        const xs = corners.map((corner) => corner[0])
        const ys = corners.map((corner) => corner[1])
        const [left, top, right, bottom] = state.clip ?? [-Infinity, -Infinity, Infinity, Infinity]
        flush()
        state.clip = [
          Math.max(left, Math.min(...xs)),
          Math.max(top, Math.min(...ys)),
          Math.min(right, Math.max(...xs)),
          Math.min(bottom, Math.max(...ys)),
        ]
        break
      }
      case 75:
        flush()
        if (view.getUint32(at, true) === 0) state.clip = undefined
        break
      case 17: {
        const mode = int(at)
        if (mode !== 1 && mode !== 7 && mode !== 8) return
        flush()
        state.scaled = mode !== 1
        state.even = mode === 7
        if (mode === 1) state.windowExtent = state.viewportExtent = [1, 1]
        settle()
        break
      }
      case 19:
        state.alternate = int(at) !== 2
        break
      case 57:
        state.clockwise = int(at) === 2
        break
      case 33:
        saved.push({ ...state, pen: { ...state.pen } })
        break
      case 34: {
        const to = int(at)
        const keep = to < 0 ? saved.length + to : to - 1
        if (keep < 0 || keep >= saved.length) break
        flush()
        state = saved[keep]
        saved.length = keep
        break
      }
      case 35:
      case 36: {
        const given = [0, 1, 2, 3, 4, 5].map((index) => view.getFloat32(at + index * 4, true))
        if (!given.every(Number.isFinite)) return
        const mode = type === 35 ? 4 : int(at + 24)
        const [a, b, c, d, e, f] = mode === 3 ? state.world : given
        const [p, q, r, s, t, u] = mode === 3 ? given : state.world
        flush()
        if (mode === 1) state.world = [1, 0, 0, 1, 0, 0]
        else if (mode === 4) state.world = given
        else if (mode === 2 || mode === 3)
          state.world = [
            a * p + b * r,
            a * q + b * s,
            c * p + d * r,
            c * q + d * s,
            e * p + f * r + t,
            e * q + f * s + u,
          ]
        break
      }
      case 38:
      case 95: {
        const from = type === 38 ? at + 4 : at + 20
        const style = view.getUint32(from, true)
        const none = (style & 0xf) === 5
        const color = colorOf(view.getUint32(from + 12, true))
        // a cosmetic pen is one device unit wide whatever the drawing is scaled by
        const geometric = type === 38 || (style & 0xf0000) === 0x10000
        objects.set(view.getUint32(at, true), {
          pen: { color: none ? null : color, width: geometric ? Math.abs(int(from + 4)) : 0 },
        })
        break
      }
      case 39:
        objects.set(view.getUint32(at, true), {
          brush: view.getUint32(at + 4, true) === 1 ? null : colorOf(view.getUint32(at + 8, true)),
        })
        break
      case 93:
      case 94:
        objects.set(view.getUint32(at, true), { pattern: true })
        break
      case 40:
        objects.delete(view.getUint32(at, true))
        break
      case 37: {
        const handle = view.getUint32(at, true)
        const stock = handle & 0x7fffffff
        flush()
        if (handle & 0x80000000) {
          if (stock <= 5) state.brush = STOCK_BRUSH[stock]
          else if (stock <= 8)
            state.pen = {
              color: stock === 8 ? null : stock === 6 ? '#ffffff' : '#000000',
              width: 0,
            }
          break
        }
        const object = objects.get(handle)
        // a brush that paints a bitmap
        if (object && 'pattern' in object) return
        if (object && 'pen' in object) state.pen = { ...object.pen }
        else if (object) state.brush = object.brush
        break
      }
      case 27:
        flush()
        state.at = [int(at), int(at + 4)]
        if (path) path.push({ start: place(...state.at), segments: [], closed: false })
        break
      case 54:
        extend([['L', place(int(at), int(at + 4))]])
        state.at = [int(at), int(at + 4)]
        break
      case 2:
      case 4:
      case 85:
      case 87: {
        const wide = type < 80
        const corners = list(at + 20, view.getUint32(at + 16, true), wide)
        if (corners.length < 2) break
        const curved = type === 2 || type === 85
        shape(
          [
            curved
              ? { start: corners[0], segments: curves(corners.slice(1)), closed: false }
              : polygon(corners, false),
          ],
          false,
        )
        break
      }
      case 3:
      case 86: {
        const corners = list(at + 20, view.getUint32(at + 16, true), type === 3)
        if (corners.length >= 2) shape([polygon(corners, true)], true)
        break
      }
      case 5:
      case 6:
      case 88:
      case 89: {
        const wide = type < 80
        const total = view.getUint32(at + 16, true)
        const corners = list(at + 20, total, wide)
        if (total === 0) break
        extend(
          type === 5 || type === 88
            ? curves(corners)
            : corners.map((corner): Segment => ['L', corner]),
        )
        state.at = last(at + 20, total, wide)
        break
      }
      case 7:
      case 8:
      case 90:
      case 91: {
        const wide = type < 80
        const figures = view.getUint32(at + 16, true)
        const total = view.getUint32(at + 20, true)
        if (figures > total || at + 24 + figures * 4 > end) return
        let from = at + 24 + figures * 4
        const closed = type === 8 || type === 91
        const made: Figure[] = []
        for (let index = 0; index < figures; index++) {
          const corners = list(from, view.getUint32(at + 24 + index * 4, true), wide)
          from += corners.length * (wide ? 8 : 4)
          if (corners.length >= 2) made.push(polygon(corners, closed))
        }
        shape(made, closed)
        break
      }
      case 42: {
        const whole = arc(at, true)
        shape([{ start: whole.start, segments: whole.segments, closed: true }], true)
        break
      }
      case 43:
      case 44: {
        const [left, top, right, bottom] = [int(at), int(at + 4), int(at + 8), int(at + 12)]
        shape(
          [
            polygon(
              [place(left, top), place(right, top), place(right, bottom), place(left, bottom)],
              true,
            ),
          ],
          true,
        )
        break
      }
      case 45:
      case 46:
      case 47:
      case 55: {
        const part = arc(at, false)
        if (type === 55) {
          extend([['L', part.start], ...part.segments])
          state.at = part.end
          break
        }
        const [left, top, right, bottom] = [int(at), int(at + 4), int(at + 8), int(at + 12)]
        const centre = place((left + right) / 2, (top + bottom) / 2)
        shape(
          [
            type === 47
              ? { start: centre, segments: [['L', part.start], ...part.segments], closed: true }
              : { start: part.start, segments: part.segments, closed: type === 46 },
          ],
          type !== 45,
        )
        break
      }
      case 59:
        flush()
        path = []
        finished = []
        break
      case 60:
        finished = path ?? []
        path = undefined
        break
      case 61: {
        const figure = path?.[path.length - 1]
        if (figure) figure.closed = true
        break
      }
      case 62:
      case 63:
      case 64: {
        const figures = finished.filter((figure) => figure.segments.length > 0)
        // filling closes every figure, and so does stroking the path it fills
        const shut = figures.map((figure) => ({ ...figure, closed: true }))
        if (type !== 64) paint(shut, true, false)
        if (type !== 62) paint(type === 63 ? shut : figures, false, true)
        finished = []
        break
      }
      case 67:
        finished = []
        break
      case 68:
        path = undefined
        finished = []
        break
    }
  }
  if (!ended) return
  flush()
  return parts.length > 0 ? parts : undefined
}
