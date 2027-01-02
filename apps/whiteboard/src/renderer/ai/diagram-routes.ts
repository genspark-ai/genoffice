import type { ArrowShape, Shape } from '../../shared/board'
import type { Box } from '../geometry'
import { LINE_LABEL } from '../shape-layout'

type Axis = NonNullable<ArrowShape['axis']>
/** How a line is led: what the layout sets on its arrow. */
export type Led = Pick<ArrowShape, 'axis' | 'shift' | 'detour' | 'avoid' | 'labelAt'>
interface Edge {
  from: string
  to: string
  label?: string
  curved?: boolean
}

// a line ends this far from its object (connectors.ts)
const END = 4
// the lanes beside the diagram: how far the first is from it, and each from the one before
const LANE = { off: 28, apart: 20 }
// lines nearer to each other than this read as one
const NEAR = 10
// the part of a gap its lines cross in when they carry labels: the rest is for those
const ABOVE_LABELS = 0.4
// the part they cross in when labels stand both above and below, and where those stand
const BETWEEN_LABELS = 0.25
const ASIDE = { above: 0.2, below: 0.71 }

// how far a board can set a run aside (board.ts)
const MAX_ASIDE = 20000

const round = (value: number) => Math.round(value * 100) / 100

// about how wide a label is drawn, with its padding
function labelWidth(text: string): number {
  const wide = (line: string) =>
    Array.from(line).reduce((sum, char) => sum + (char.codePointAt(0)! > 255 ? 13 : 7), 0)
  return Math.min(LINE_LABEL.wide, Math.max(...text.split('\n').map(wide))) + LINE_LABEL.pad
}

/**
 * How the lines of a laid out diagram run, so that each can be followed: `at` holds the boxes with x
 * across the flow and y along it, `layers` their rows.
 * - From one row to the next, a line crosses in the gap between them at a height that only lines
 *   of the same start share.
 * - A line past a row goes down the column of one of its ends when nothing stands there.
 * - Every other line, and every one that leads back, leaves and arrives at the sides of its
 *   objects and runs in a lane of its own beside the diagram. It must not leave at the bottom and
 *   arrive at the top as the others do: a line back would lie on the line there and read
 *   as one arrow with two heads.
 */
export function routeLines(
  layers: readonly string[][],
  at: ReadonlyMap<string, Box>,
  down: boolean,
  edges: readonly Edge[],
): Led[] {
  const axis: Axis = down ? 'vertical' : 'horizontal'
  const rank = new Map(layers.flatMap((layer, depth) => layer.map((id) => [id, depth] as const)))
  const middle = (id: string) => at.get(id)!.x + at.get(id)!.width / 2
  const top = layers.map((layer) => Math.min(...layer.map((id) => at.get(id)!.y)))
  const bottom = layers.map((layer) =>
    Math.max(...layer.map((id) => at.get(id)!.y + at.get(id)!.height)),
  )
  const drawn: Led[] = edges.map(() => ({ axis }))

  // lines that run down a column past other rows, so that no two lie on each other there
  const columns: { x: number; from: number; to: number; edge: Edge }[] = []
  const open = (edge: Edge, x: number, first: number, last: number) => {
    for (let depth = first; depth <= last; depth++)
      for (const id of layers[depth]) {
        const box = at.get(id)!
        if (x > box.x - NEAR && x < box.x + box.width + NEAR) return false
      }
    return !columns.some(
      (line) =>
        Math.abs(line.x - x) < NEAR &&
        line.from <= last &&
        line.to >= first &&
        // lines of one start or end read as one that branches, but one of them would run
        // through the label of the other
        ((line.edge.from !== edge.from && line.edge.to !== edge.to) ||
          line.edge.label ||
          edge.label),
    )
  }
  const gaps = layers.map(() => [] as number[])
  const beside: number[] = []
  edges.forEach((edge, index) => {
    const [first, last] = [rank.get(edge.from)!, rank.get(edge.to)!]
    if (last - first === 1) gaps[first].push(index)
    else if (last > first) {
      const column = [
        { x: middle(edge.to), gap: first },
        { x: middle(edge.from), gap: last - 1 },
      ].find(({ x }) => open(edge, x, first + 1, last - 1))
      if (column) {
        columns.push({ x: column.x, from: first + 1, to: last - 1, edge })
        gaps[column.gap].push(index)
        // a curve takes no `shift`, and the objects it passes may be moved: it goes round them
        drawn[index].avoid = true
      } else beside.push(index)
    } else beside.push(index)
  })

  const where = (edge: Edge) => {
    const from = at.get(edge.from)!
    const to = at.get(edge.to)!
    return {
      x1: middle(edge.from),
      x2: middle(edge.to),
      y1: from.y + from.height + END,
      y2: to.y - END,
    }
  }
  // from above, whichever gap they turn in
  const arriving = (to: string) =>
    edges.filter((edge) => edge.to === to && rank.get(edge.from)! < rank.get(to)!).length
  gaps.forEach((lines, depth) => {
    if (!lines.length) return
    const room = top[depth + 1] - bottom[depth]
    // the lines that turn in this gap, those of one start together
    const starts = new Map<string, number[]>()
    for (const index of lines) {
      const { x1, x2 } = where(edges[index])
      if (Math.abs(x1 - x2) < 1) continue
      starts.set(edges[index].from, [...(starts.get(edges[index].from) ?? []), index])
    }
    const runs = [...starts].map(([from, own]) => {
      const ends = own.map((index) => middle(edges[index].to))
      const x = middle(from)
      return { from, own, x, ends, lo: Math.min(x, ...ends), hi: Math.max(x, ...ends), track: 0 }
    })
    // a start above the end of another line turns before that line comes down on its column
    const before = (a: (typeof runs)[number], b: (typeof runs)[number]) =>
      b.ends.some((x) => Math.abs(x - a.x) < NEAR)
    // lines that all lead to one object join on their way there
    const joining = (a: (typeof runs)[number], b: (typeof runs)[number]) =>
      [...a.own, ...b.own].every((index) => edges[index].to === edges[a.own[0]].to)
    const left = [...runs].sort((a, b) => a.lo - b.lo)
    const placed: typeof runs = []
    while (left.length) {
      const free = left.findIndex(
        (run) => !left.some((other) => other !== run && before(other, run)),
      )
      const [run] = left.splice(Math.max(0, free), 1)
      run.track = Math.max(
        0,
        ...placed.filter((other) => before(other, run)).map((other) => other.track + 1),
      )
      while (
        placed.some(
          (other) =>
            other.track === run.track &&
            run.lo < other.hi + NEAR &&
            other.lo < run.hi + NEAR &&
            !joining(run, other),
        )
      )
        run.track++
      placed.push(run)
    }
    const tracks = Math.max(0, ...runs.map((run) => run.track + 1))
    // a label stands on the last run of an elbow, over the object the line leads to, where more
    // lines arrive on the run across. A level last run is as short as the gap and has no room
    // for the words beside its arrowhead, and a curve has no such run: theirs is halfway
    const straight = (index: number) =>
      Math.abs(middle(edges[index].from) - middle(edges[index].to)) < 1
    const onLast = (index: number) =>
      down &&
      edges[index].label &&
      !edges[index].curved &&
      !straight(index) &&
      arriving(edges[index].to) === 1
    const skips = (index: number) => rank.get(edges[index].to)! > rank.get(edges[index].from)! + 1
    // lines straight through the gap carry their label halfway. A line that leaves with one turns
    // before its label and a line that joins one at its object after it, as it would else run
    // through the words; in a level gap only where the words beside the turn are short enough
    const through = lines.filter((index) => edges[index].label && straight(index) && !skips(index))
    const turning = runs.flatMap((run) => run.own)
    const joined = (index: number) => turning.some((other) => edges[other].to === edges[index].to)
    const parted = (index: number) =>
      turning.some((other) => edges[other].from === edges[index].from)
    const share = room * ABOVE_LABELS
    const fits =
      down || turning.every((index) => skips(index) || labelWidth(edges[index].label ?? '') < share)
    const late = through.some(joined)
    const early = lines.some(onLast) || through.some(parted) || (through.length > 0 && !late)
    // where both are needed the lines turn in the middle, and the labels make way instead
    const between = down && early && late
    const used = between ? room * BETWEEN_LABELS : fits && (early || late) ? share : room
    const first = between ? (room - used) / 2 : early ? 0 : room - used
    if (between)
      for (const index of through) drawn[index].labelAt = joined(index) ? ASIDE.above : ASIDE.below
    for (const run of runs) {
      const turn = bottom[depth] + first + (used * (run.track + 1)) / (tracks + 1)
      for (const index of run.own) {
        const { x1, x2, y1, y2 } = where(edges[index])
        const shift = round(turn - (y1 + y2) / 2)
        const line = drawn[index]
        if (Math.abs(shift) >= 0.5) line.shift = down ? { y: shift } : { x: shift }
        if (!onLast(index)) continue
        const across = Math.abs(x2 - x1)
        const last = Math.min(y2 - turn, room - used)
        line.labelAt = round(1 - last / 2 / (y2 - y1 + across))
      }
    }
  })

  // the objects further out in the row of `id`, which a line to that side would pass behind
  const outside = (id: string, far: boolean) =>
    layers[rank.get(id)!].filter((other) =>
      far ? at.get(other)!.x > at.get(id)!.x : at.get(other)!.x < at.get(id)!.x,
    ).length
  const lanes = { far: [], near: [] } as Record<
    'far' | 'near',
    { lo: number; hi: number; x: number }[]
  >
  const sides = new Map<string, { index: number; end: 'from' | 'to'; order: number }[]>()
  const span = (index: number) =>
    Math.abs(rank.get(edges[index].from)! - rank.get(edges[index].to)!)
  const mids = new Map<number, number>()
  // the short ones first, so they take the lanes next to the diagram
  for (const index of [...beside].sort((a, b) => span(a) - span(b) || a - b)) {
    const edge = edges[index]
    const cost = (far: boolean) => outside(edge.from, far) + outside(edge.to, far)
    const back = rank.get(edge.to)! <= rank.get(edge.from)!
    const balance = lanes.far.length - lanes.near.length
    const far = cost(true) === cost(false) ? back || balance <= 0 : cost(true) < cost(false)
    const lo = Math.min(rank.get(edge.from)!, rank.get(edge.to)!)
    const hi = Math.max(rank.get(edge.from)!, rank.get(edge.to)!)
    // what stands beside the two objects, as the board measures the lane when it draws it
    const [a, b] = [at.get(edge.from)!, at.get(edge.to)!]
    const above = Math.min(a.y, b.y)
    const under = Math.max(a.y + a.height, b.y + b.height)
    const passed = [...at.values()].filter((box) => box.y < under && box.y + box.height > above)
    const out = far ? 1 : -1
    const edgeOf = far
      ? Math.max(...passed.map((box) => box.x + box.width))
      : Math.min(...passed.map((box) => box.x))
    // a label is centred on its lane: half of it must clear the objects beside it. In a diagram
    // that runs to the right the lane is level and the label only needs its height
    const half = edge.label ? (down ? labelWidth(edge.label) / 2 : 12) : 0
    const taken = far ? lanes.far : lanes.near
    let x = edgeOf + out * (LANE.off + half)
    for (let moved = true; moved;) {
      moved = false
      for (const lane of taken)
        if (lane.lo <= hi && lane.hi >= lo && Math.abs(lane.x - x) < LANE.apart + half - 1) {
          x = lane.x + out * (LANE.apart + half)
          moved = true
        }
    }
    taken.push({ lo, hi, x })
    const side = down ? (far ? 'right' : 'left') : far ? 'bottom' : 'top'
    drawn[index].detour = { side, offset: round(Math.abs(x - edgeOf)) }
    // where a sibling stands beside an end, the line leaves through the gap between the rows
    if (outside(edge.from, far) + outside(edge.to, far) > 0) continue
    mids.set(index, x)
    for (const end of ['from', 'to'] as const) {
      const id = edge[end]
      const other = end === 'from' ? edge.to : edge.from
      const up = rank.get(other)! < rank.get(id)!
      const reach = Math.abs(x - edgeOf)
      const key = `${id}\u0000${far}`
      // from the top: lines up, the nearest lane first, then lines down, the farthest first
      const order = up ? reach - 1e6 : 1e6 - reach
      sides.set(key, [...(sides.get(key) ?? []), { index, end, order }])
    }
  }
  for (const ends of sides.values()) {
    ends.sort((a, b) => a.order - b.order)
    ends.forEach(({ index, end }, place) => {
      drawn[index].detour![end] = round((place + 1) / (ends.length + 1))
    })
  }
  // on the lane, not on the longer of the two runs out to it
  for (const [index, x] of mids) {
    const edge = edges[index]
    if (!edge.label) continue
    const far = ['right', 'bottom'].includes(drawn[index].detour!.side)
    const out = (id: string) => {
      const box = at.get(id)!
      return far ? x - box.x - box.width - END : box.x - END - x
    }
    const along = (end: 'from' | 'to') =>
      at.get(edge[end])!.y + at.get(edge[end])!.height * drawn[index].detour![end]!
    const lane = Math.abs(along('from') - along('to'))
    const all = out(edge.from) + lane + out(edge.to)
    drawn[index].labelAt = round((out(edge.from) + lane / 2) / all)
  }
  // further out than a board stores, which then could not be saved: joined directly
  return drawn.map((line) =>
    Math.max(Math.abs(line.shift?.x ?? line.shift?.y ?? 0), line.detour?.offset ?? 0) > MAX_ASIDE
      ? { axis, avoid: true }
      : line,
  )
}

const LINE = 22
// a diamond or an ellipse gives its words this share of its width, less the padding
const ROUND = { share: 0.62, wide: 250 }

/** `shape` tall enough for its words at the board's own text size; a diamond or an ellipse wider too. */
export function roomForWords(shape: Shape): Shape {
  if (shape.type === 'diamond' || shape.type === 'ellipse') {
    const rows = (width: number) => lines(shape.text, width * ROUND.share - 20)
    if (rows(shape.width) <= 2) return shape
    const width = ROUND.wide
    return { ...shape, width, height: Math.max(shape.height, Math.ceil(rows(width) * LINE * 2.3)) }
  }
  if (shape.type !== 'rectangle' && shape.type !== 'note') return shape
  const height = lines(shape.text, shape.width - 28) * LINE + 24
  return height > shape.height ? { ...shape, height } : shape
}

// how many rows words take, broken between words as they are drawn; a wide character counts for two
function lines(text: string, width: number): number {
  const most = Math.max(4, Math.floor(width / 8.6))
  const units = (word: string) =>
    Array.from(word).reduce((sum, char) => sum + (char.codePointAt(0)! > 255 ? 2 : 1), 0)
  return text.split('\n').reduce((sum, row) => {
    let [rows, used] = [1, 0]
    for (const word of row.split(' ')) {
      const long = units(word)
      if (used && used + 1 + long > most) [rows, used] = [rows + 1, 0]
      used += (used ? 1 : 0) + long
      if (used > most) {
        rows += Math.ceil(used / most) - 1
        used = used % most || most
      }
    }
    return sum + rows
  }, 0)
}
