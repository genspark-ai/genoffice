import { describe, expect, it } from 'vitest'
import { tableGridlineSegments } from '../src/renderer/table-gridlines'

const line = { color: '#000000', widthPx: 1 } as never
const cell = (x: number, y: number, borders?: Record<string, unknown>) => ({
  x,
  y,
  w: 100,
  h: 40,
  ...(borders ? { borders } : {}),
})

describe('View Gridlines segments', () => {
  it('gives every edge of a borderless table once', () => {
    const segs = tableGridlineSegments([cell(0, 0), cell(100, 0), cell(0, 40), cell(100, 40)])
    // 6 vertical and 6 horizontal cell edges on a 2x2 grid
    expect(segs).toHaveLength(12)
    expect(segs).toContainEqual([100, 0, 100, 40])
  })

  it('leaves out an edge that has a border, from either cell on it', () => {
    const all = { l: line, r: line, t: line, b: line }
    expect(tableGridlineSegments([cell(0, 0, all), cell(100, 0, all)])).toEqual([])
    const segs = tableGridlineSegments([cell(0, 0), cell(100, 0, { l: line })])
    expect(segs).not.toContainEqual([100, 0, 100, 40])
    expect(segs).toContainEqual([0, 0, 0, 40])
    expect(segs).toHaveLength(6)
  })
})
