import { describe, expect, it } from 'vitest'
import { stepAside, type Box } from '../src/renderer/geometry'

const box = (x: number, y: number, width: number, height: number): Box => ({ x, y, width, height })

describe('where a template lands beside what is on the board', () => {
  const template = box(0, 0, 400, 300)

  it('stays where it is on an empty board, and where nothing is near', () => {
    expect(stepAside(template, [], 72)).toBe(0)
    expect(stepAside(template, [box(1000, 0, 100, 100), box(0, 900, 100, 100)], 72)).toBe(0)
  })

  it('moves right, clear of what it would cover, with the gap between them', () => {
    expect(stepAside(template, [box(-50, 100, 200, 100)], 72)).toBe(150 + 72)
  })

  it('keeps moving while the next spot is taken too, whatever order the objects are in', () => {
    const taken = [box(900, 0, 100, 100), box(500, 0, 100, 100), box(100, 0, 100, 100)]
    expect(stepAside(template, taken, 72)).toBe(1000 + 72)
  })

  it('takes a space between objects that is wide enough', () => {
    expect(stepAside(template, [box(0, 0, 100, 100), box(700, 0, 100, 100)], 72)).toBe(172)
  })

  it('keeps the gap from an object it would only come close to', () => {
    expect(stepAside(template, [box(-60, 0, 50, 50)], 72)).toBe(62)
    expect(stepAside(template, [box(0, 372, 50, 50)], 72)).toBe(0)
  })
})
