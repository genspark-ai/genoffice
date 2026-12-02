import { describe, it, expect } from 'vitest'
import type { PictureRenderNode } from '@genoffice/pptx-render'
import { strokeBounds, type InkStroke } from '../src/renderer/ink'
import {
  erasePart,
  eraseSegment,
  lassoHits,
  pageStroke,
  type InkEntry,
} from '../src/renderer/ink-erase'

const line = (x1: number, y1: number, x2: number, y2: number): InkStroke => ({
  tool: 'pen',
  color: '000000',
  width: 2,
  points: [
    { x: x1, y: y1 },
    { x: x2, y: y2 },
  ],
})

/** an ink node as the editor keeps it: points relative to the box, the box on the slide */
function entry(id: string, stroke: InkStroke, scale = 1): InkEntry {
  const b = strokeBounds(stroke)
  const rel = { ...stroke, points: stroke.points.map((p) => ({ x: p.x - b.x, y: p.y - b.y })) }
  const node = {
    sourceId: id,
    type: 'picture',
    box: { x: b.x, y: b.y, w: b.w * scale, h: b.h * scale },
  } as unknown as PictureRenderNode
  return { node, stroke: rel }
}

const xs = (s: InkStroke) => [s.points[0]!.x, s.points.at(-1)!.x].map(Math.round)

describe('pageStroke', () => {
  it('puts the points back where the stroke sits, following a resize', () => {
    const moved = pageStroke(entry('a', line(10, 10, 110, 10), 2))
    expect(moved.points[0]!.x).toBeCloseTo(12, 0)
    expect(moved.points[1]!.x).toBeCloseTo(212, 0)
    expect(moved.width).toBe(4)
  })
})

describe('erasePart', () => {
  it('cuts the stretch under the eraser and keeps both ends as strokes', () => {
    const left = erasePart(line(0, 0, 100, 0), [{ x: 50, y: 0 }], 4)!
    expect(left).toHaveLength(2)
    expect(xs(left[0]!)).toEqual([0, 44])
    expect(xs(left[1]!)).toEqual([56, 100])
    expect(left[0]!.color).toBe('000000')
  })

  it('leaves a stroke it did not reach alone, and removes one it covered', () => {
    expect(erasePart(line(0, 0, 100, 0), [{ x: 50, y: 40 }], 4)).toBeNull()
    expect(erasePart(line(48, 0, 52, 0), [{ x: 50, y: 0 }], 10)).toEqual([])
  })
})

describe('eraseSegment', () => {
  const crossing = [line(30, -20, 30, 20), line(70, -20, 70, 20)]

  it('removes the touched stretch between the strokes that cross it', () => {
    const left = eraseSegment(line(0, 0, 100, 0), crossing, [{ x: 50, y: 0 }], 3)!
    expect(left).toHaveLength(2)
    expect(xs(left[0]!)).toEqual([0, 30])
    expect(xs(left[1]!)).toEqual([70, 100])
  })

  it('removes an end stretch out to the end of the stroke', () => {
    const left = eraseSegment(line(0, 0, 100, 0), crossing, [{ x: 90, y: 0 }], 3)!
    expect(left).toHaveLength(1)
    expect(xs(left[0]!)).toEqual([0, 70])
  })

  it('removes the whole stroke when nothing crosses it', () => {
    expect(eraseSegment(line(0, 0, 100, 0), [], [{ x: 50, y: 0 }], 3)).toEqual([])
    expect(eraseSegment(line(0, 0, 100, 0), [], [{ x: 50, y: 50 }], 3)).toBeNull()
  })
})

describe('lassoHits', () => {
  const loop = [
    { x: 0, y: 0 },
    { x: 60, y: 0 },
    { x: 60, y: 60 },
    { x: 0, y: 60 },
  ]

  it('picks the strokes mostly inside the loop', () => {
    const entries = [
      entry('in', line(10, 10, 50, 50)),
      entry('mostly', line(20, 30, 70, 30)),
      entry('out', line(100, 10, 150, 50)),
      entry('barely', line(50, 30, 150, 30)),
    ]
    expect(lassoHits(entries, loop)).toEqual(['in', 'mostly'])
    expect(lassoHits(entries, loop.slice(0, 2))).toEqual([])
  })
})
