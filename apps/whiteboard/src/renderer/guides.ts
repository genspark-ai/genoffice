import type { Point, Shape } from '../shared/board'
import { extent, overlaps, type Box } from './geometry'

export interface Guide {
  x1: number
  y1: number
  x2: number
  y2: number
}
interface Line {
  at: number
  lo: number
  hi: number
}
export interface SnapTargets {
  x: Line[]
  y: Line[]
  boxes: Box[]
}
// `rate` is how far the probe travels per unit the dragged edge travels: a center moves at half speed
interface Probe {
  at: number
  rate: number
}

const NEAR = 0.01

export function snapTargets(
  shapes: readonly Shape[],
  skip: ReadonlySet<string>,
  view?: Box,
): SnapTargets {
  const boxes = shapes
    .filter(
      (shape) =>
        shape.type !== 'arrow' && shape.type !== 'pen' && !shape.locked && !skip.has(shape.id),
    )
    .map((shape): Box => extent(shape))
    .filter((box) => !view || overlaps(view, box))
  const x: Line[] = []
  const y: Line[] = []
  for (const box of boxes)
    for (const part of [0, 0.5, 1]) {
      x.push({ at: box.x + box.width * part, lo: box.y, hi: box.y + box.height })
      y.push({ at: box.y + box.height * part, lo: box.x, hi: box.x + box.width })
    }
  x.sort((a, b) => a.at - b.at)
  y.sort((a, b) => a.at - b.at)
  return { x, y, boxes }
}

function firstFrom(lines: Line[], at: number): number {
  let lo = 0
  let hi = lines.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (lines[mid].at < at) lo = mid + 1
    else hi = mid
  }
  return lo
}

function nearest(lines: Line[], probes: Probe[], reach: number): number | undefined {
  let best: number | undefined
  for (const probe of probes) {
    const index = firstFrom(lines, probe.at)
    for (const line of [lines[index - 1], lines[index]]) {
      if (!line) continue
      const delta = (line.at - probe.at) / probe.rate
      if (Math.abs(delta) <= reach && (best === undefined || Math.abs(delta) < Math.abs(best)))
        best = delta
    }
  }
  return best
}

function matched(lines: Line[], probes: number[], lo: number, hi: number): Line[] {
  const found: Line[] = []
  for (const at of new Set(probes)) {
    let line: Line | undefined
    for (let i = firstFrom(lines, at - NEAR); i < lines.length && lines[i].at <= at + NEAR; i++)
      line = {
        at,
        lo: Math.min(line?.lo ?? lo, lines[i].lo),
        hi: Math.max(line?.hi ?? hi, lines[i].hi),
      }
    if (line) found.push(line)
  }
  return found
}

const upright = (line: Line): Guide => ({ x1: line.at, y1: line.lo, x2: line.at, y2: line.hi })
const level = (line: Line): Guide => ({ x1: line.lo, y1: line.at, x2: line.hi, y2: line.at })
const turned = (box: Box): Box => ({ x: box.y, y: box.x, width: box.height, height: box.width })

// Along x: centered between the neighbours on both sides, or as far from one as it is from the next.
function spacing(box: Box, boxes: readonly Box[], reach: number) {
  const mid = box.x + box.width / 2
  const row = boxes.filter((b) => b.y < box.y + box.height && b.y + b.height > box.y)
  const before = row
    .filter((b) => b.x + b.width <= mid)
    .sort((a, b) => b.x + b.width - a.x - a.width)
  const after = row.filter((b) => b.x >= mid).sort((a, b) => a.x - b.x)
  const left = before[0]
  const right = after[0]
  const options: { x: number; gaps: [number, number][] }[] = []
  if (left && right && right.x - left.x - left.width >= box.width) {
    const x = (left.x + left.width + right.x - box.width) / 2
    options.push({
      x,
      gaps: [
        [left.x + left.width, x],
        [x + box.width, right.x],
      ],
    })
  }
  const farLeft = left && before.find((b) => b.x + b.width <= left.x)
  if (left && farLeft) {
    const x = 2 * left.x + left.width - farLeft.x - farLeft.width
    options.push({
      x,
      gaps: [
        [farLeft.x + farLeft.width, left.x],
        [left.x + left.width, x],
      ],
    })
  }
  const farRight = right && after.find((b) => b.x >= right.x + right.width)
  if (right && farRight) {
    const x = 2 * right.x + right.width - farRight.x - box.width
    options.push({
      x,
      gaps: [
        [x + box.width, right.x],
        [right.x + right.width, farRight.x],
      ],
    })
  }
  let best: (typeof options)[number] | undefined
  for (const option of options)
    if (
      Math.abs(option.x - box.x) <= reach &&
      (!best || Math.abs(option.x - box.x) < Math.abs(best.x - box.x))
    )
      best = option
  return best
}

export function snapMove(
  box: Box,
  targets: SnapTargets,
  reach: number,
): Point & { guides: Guide[] } {
  const probes = (start: number, size: number) =>
    [0, 0.5, 1].map((part) => ({ at: start + size * part, rate: 1 }))
  const lineX = nearest(targets.x, probes(box.x, box.width), reach)
  const lineY = nearest(targets.y, probes(box.y, box.height), reach)
  const evenX = lineX === undefined ? spacing(box, targets.boxes, reach) : undefined
  const evenY =
    lineY === undefined ? spacing(turned(box), targets.boxes.map(turned), reach) : undefined
  const x = lineX ?? (evenX ? evenX.x - box.x : 0)
  const y = lineY ?? (evenY ? evenY.x - box.y : 0)
  const at = { ...box, x: box.x + x, y: box.y + y }
  const ends = (start: number, size: number) => [start, start + size / 2, start + size]
  const guides = [
    ...matched(targets.x, ends(at.x, at.width), at.y, at.y + at.height).map(upright),
    ...matched(targets.y, ends(at.y, at.height), at.x, at.x + at.width).map(level),
    ...(evenX?.gaps ?? []).map(([lo, hi]) => level({ at: at.y + at.height / 2, lo, hi })),
    ...(evenY?.gaps ?? []).map(([lo, hi]) => upright({ at: at.x + at.width / 2, lo, hi })),
  ]
  return { x, y, guides }
}

export function snapCorner(
  fixed: Point,
  corner: Point,
  targets: SnapTargets,
  reach: number,
): { point: Point; guides: Guide[] } {
  const probes = (from: number, to: number) => [
    { at: to, rate: 1 },
    { at: (from + to) / 2, rate: 0.5 },
  ]
  const point = {
    x: corner.x + (nearest(targets.x, probes(fixed.x, corner.x), reach) ?? 0),
    y: corner.y + (nearest(targets.y, probes(fixed.y, corner.y), reach) ?? 0),
  }
  const span = (a: number, b: number): [number, number] => [Math.min(a, b), Math.max(a, b)]
  const guides = [
    ...matched(targets.x, [point.x, (fixed.x + point.x) / 2], ...span(fixed.y, point.y)).map(
      upright,
    ),
    ...matched(targets.y, [point.y, (fixed.y + point.y) / 2], ...span(fixed.x, point.x)).map(level),
  ]
  return { point, guides }
}
