import { describe, expect, it } from 'vitest'
import type { ArrowShape, Point } from '../src/shared/board'
import { jumpedPath, jumpSize, lineJumps } from '../src/renderer/line-jumps'
import { lookOf, withStyle } from '../src/renderer/style'

const line = (id: string, points: Point[], extra: Partial<ArrowShape> = {}): ArrowShape => {
  const x = Math.min(...points.map((p) => p.x))
  const y = Math.min(...points.map((p) => p.y))
  return {
    id,
    type: 'arrow',
    x,
    y,
    width: Math.max(1, Math.max(...points.map((p) => p.x)) - x),
    height: Math.max(1, Math.max(...points.map((p) => p.y)) - y),
    color: '#253247',
    strokeWidth: 2,
    points: points.map((p) => ({ x: p.x - x, y: p.y - y })),
    ...extra,
  }
}
const down = (id: string, x: number, extra: Partial<ArrowShape> = {}) =>
  line(
    id,
    [
      { x, y: 0 },
      { x, y: 300 },
    ],
    extra,
  )
const across = (id: string, y: number, extra: Partial<ArrowShape> = {}) =>
  line(
    id,
    [
      { x: 0, y },
      { x: 400, y },
    ],
    extra,
  )
const plain = (found: Map<string, { style: string; at: number[] }>) =>
  Object.fromEntries([...found].map(([id, hops]) => [id, `${hops.style} ${hops.at.join(',')}`]))

describe('line jumps', () => {
  it('make every line hop the lines drawn below it once the board has them', () => {
    const shapes = [down('a', 100), across('h', 150), down('b', 300)]
    // the board's own: h, drawn above a, hops it; b, drawn above h, hops h
    expect(plain(lineJumps(shapes, { style: 'arc' }))).toEqual({ h: 'arc 100', b: 'arc 150' })
    // without them nothing hops, and hidden ones hop nothing either
    expect(lineJumps(shapes).size).toBe(0)
    expect(lineJumps(shapes, { style: 'arc', hidden: true }).size).toBe(0)
  })

  it("let a line keep out of the board's, or hop in a style of its own", () => {
    const shapes = [
      down('a', 100),
      across('h', 150, { jump: 'never' }),
      down('b', 300, { jump: 'square' }),
    ]
    expect(plain(lineJumps(shapes, { style: 'arc' }))).toEqual({ b: 'square 150' })
    // a line with a style of its own hops even on a board without line jumps
    expect(plain(lineJumps(shapes))).toEqual({ b: 'square 150' })
  })

  it("hop by the board's axis: runs along it over the lines across them, drawn below or above", () => {
    const first = line('first', [
      { x: 0, y: 50 },
      { x: 200, y: 50 },
      { x: 200, y: 300 },
    ])
    const second = line('second', [
      { x: 60, y: 0 },
      { x: 60, y: 200 },
      { x: 300, y: 200 },
    ])
    // each hops the other where its level run crosses the other's upright one, whichever is on
    // top, and no crossing is hopped twice
    expect(plain(lineJumps([first, second], { style: 'arc', on: 'horizontal' }))).toEqual({
      first: 'arc 60',
      second: 'arc 340',
    })
    expect(plain(lineJumps([first, second], { style: 'gap', on: 'vertical' }))).toEqual({
      first: 'gap 350',
      second: 'gap 50',
    })
  })

  it('cross flat where there is no room for a hop: near an end, a turn, or the last hop', () => {
    const size = jumpSize(2)
    const found = lineJumps(
      [down('a', size - 2), down('b', 200), down('c', 205), across('h', 150)],
      { style: 'gap' },
    )
    expect(found.get('h')?.at).toEqual([200])
  })

  it('hop on a curve of ordinary length, drawn across the short chords it is stored as', () => {
    // a curve stored as 32 chords of about 11 px, too short each to hold a hop of their own
    const bend = Array.from({ length: 33 }, (_, i) => {
      const t = i / 32
      return { x: 300 * t, y: 100 * (1 - t) * (1 - t) + 2 * (1 - t) * t * -50 + 100 * t * t }
    })
    const curve = line('curve', bend, { route: 'curved' })
    const found = lineJumps([down('d', 170), curve], { style: 'arc' })
    const hops = found.get('curve')
    expect(hops?.at).toHaveLength(1)
    // where it crosses the line at x = 170, a little past halfway
    let along = 0
    for (let i = 1; i < bend.length && bend[i - 1].x < 170; i++) {
      const a = bend[i - 1]
      const b = bend[i]
      const share = Math.min(1, (170 - a.x) / (b.x - a.x))
      along += Math.hypot(b.x - a.x, b.y - a.y) * share
    }
    expect(Math.abs(hops!.at[0] - along)).toBeLessThan(0.5)
    // the hop spans the chords around the crossing: the path goes on from the hop's far end,
    // never back over the chords it hopped
    const size = jumpSize(2)
    const path = jumpedPath(bend, hops!.at, 'gap', size)
    const xs = [...path.matchAll(/[ML](-?[\d.]+) /g)].map((m) => Number(m[1]))
    expect(xs).toEqual([...xs].sort((a, b) => a - b))
    const gap = path.split(' M')[1].split(' ')
    expect(Math.abs(Number(gap[0]) - (170 + size))).toBeLessThan(1)
    // still clear of the curve's ends: a crossing that near one is crossed flat
    expect(lineJumps([down('d', 3), curve], { style: 'arc' }).get('curve')).toBeUndefined()
  })

  it('draw each style over the crossing, rising above a level run and left of an upright one', () => {
    const points = [
      { x: 0, y: 0 },
      { x: 100, y: 0 },
    ]
    expect(jumpedPath(points, [50], 'gap', 5)).toBe('M0 0 L45 0 M55 0 L100 0')
    expect(jumpedPath(points, [50], 'square', 5)).toBe('M0 0 L45 0 L45 -5 L55 -5 L55 0 L100 0')
    expect(jumpedPath(points, [50], 'sharp', 5)).toBe('M0 0 L45 0 L50 -5 L55 0 L100 0')
    expect(jumpedPath(points, [50], 'arc', 5)).toBe('M0 0 L45 0 C45 -6.67 55 -6.67 55 0 L100 0')
    // a line run the other way still hops up; an upright one hops to the left
    expect(jumpedPath([...points].reverse(), [50], 'sharp', 5)).toBe(
      'M100 0 L55 0 L50 -5 L45 0 L0 0',
    )
    expect(
      jumpedPath(
        [
          { x: 0, y: 0 },
          { x: 0, y: 100 },
        ],
        [50],
        'sharp',
        5,
      ),
    ).toBe('M0 0 L0 45 L-5 50 L0 55 L0 100')
  })

  it("are part of a line's look: set from the style panel and carried by copying the look", () => {
    const own = withStyle(across('h', 0), { jump: 'square' }) as ArrowShape
    expect(own.jump).toBe('square')
    const never = withStyle(own, { jump: 'never' }) as ArrowShape
    expect(never.jump).toBe('never')
    // back to the board's: the line carries nothing of its own
    expect('jump' in (withStyle(never, { jump: 'board' }) as ArrowShape)).toBe(false)
    expect(lookOf(own).patch).toMatchObject({ jump: 'square' })
  })
})
