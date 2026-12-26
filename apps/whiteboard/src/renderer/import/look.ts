import { withLineEnds, type ArrowShape, type LineEnd, type Point } from '../../shared/board'
import { arrowThrough } from '../connectors'
import type { Box } from '../geometry'

const NAMED: Record<string, string> = {
  black: '#000000',
  white: '#ffffff',
  red: '#ff0000',
  green: '#008000',
  blue: '#0000ff',
  yellow: '#ffff00',
  orange: '#ffa500',
  gray: '#808080',
  grey: '#808080',
}

/** A colour as `#rrggbb`: from that, `#rgb`, `#rrggbbaa` or a common name; nothing otherwise. */
export function hexColor(value: unknown): string | undefined {
  if (typeof value !== 'string') return
  const text = value.trim().toLowerCase()
  if (/^#[0-9a-f]{6}$/.test(text)) return text
  if (/^#[0-9a-f]{8}$/.test(text)) return text.slice(0, 7)
  if (/^#[0-9a-f]{3}$/.test(text)) return `#${[...text.slice(1)].map((c) => c + c).join('')}`
  return NAMED[text]
}

// far enough apart for any drawing, and a line between two of them still fits the board
const REACH = 5e6

/** Where the line from the middle of the box toward `toward` crosses its edge. */
export function edgePoint(box: Box, toward: Point): Point {
  const middle = { x: box.x + box.width / 2, y: box.y + box.height / 2 }
  const dx = toward.x - middle.x
  const dy = toward.y - middle.y
  if (!dx && !dy) return middle
  const scale = Math.min(
    dx ? box.width / 2 / Math.abs(dx) : Infinity,
    dy ? box.height / 2 / Math.abs(dy) : Infinity,
  )
  return { x: middle.x + dx * scale, y: middle.y + dy * scale }
}

/**
 * A line through the points as the board keeps one. A head only at its start turns the line
 * round, since the board draws a lone head at the end, and its ports with it. A line held by
 * its objects keeps them, bent or not: a straight one keeps its inner points as bends.
 */
export function lineThrough(
  line: ArrowShape,
  path: readonly Point[],
  heads: { start: boolean | LineEnd; end: boolean | LineEnd },
): ArrowShape {
  const mark = (head: boolean | LineEnd): LineEnd =>
    head === true ? 'open' : head === false ? 'none' : head
  const start = mark(heads.start)
  const end = mark(heads.end)
  const back = start !== 'none' && end === 'none'
  const points = (back ? [...path].reverse() : [...path]).map((point) => ({
    x: clampNumber(point.x, -REACH, REACH),
    y: clampNumber(point.y, -REACH, REACH),
  }))
  const { from, to, fromAt, toAt, ...rest } = line
  const first = back ? to : from
  const last = back ? from : to
  const firstAt = back ? toAt : fromAt
  const lastAt = back ? fromAt : toAt
  const held = {
    ...rest,
    ...(first ? { from: first } : {}),
    ...(last ? { to: last } : {}),
    ...(first && firstAt ? { fromAt: firstAt } : {}),
    ...(last && lastAt ? { toAt: lastAt } : {}),
  }
  return arrowThrough(withLineEnds(held, back ? 'none' : start, back ? start : end), points)
}

/** The number within the bounds; zero, within them, for anything that is not one. */
export function clampNumber(value: unknown, low: number, high: number): number {
  const number = typeof value === 'number' && Number.isFinite(value) ? value : 0
  return Math.min(high, Math.max(low, number))
}
