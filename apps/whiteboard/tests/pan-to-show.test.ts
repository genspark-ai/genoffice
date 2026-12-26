import { describe, expect, it } from 'vitest'
import { clearSpan, panToShow } from '../src/renderer/geometry'

describe('bringing a new object into view', () => {
  it('leaves what shows already, even close to an edge', () => {
    expect(panToShow(100, 300, 0, 800, 48)).toBe(0)
    expect(panToShow(10, 790, 0, 800, 48)).toBe(0)
  })

  it('moves what is past an edge just inside it', () => {
    expect(panToShow(700, 900, 0, 800, 48)).toBe(-148)
    expect(panToShow(-120, 80, 0, 800, 48)).toBe(168)
  })

  it('counts only the part of the board a panel leaves clear', () => {
    // a panel over the left 400: a topic under it moves right of it
    expect(panToShow(100, 300, 400, 400, 48)).toBe(348)
    expect(panToShow(460, 660, 400, 400, 48)).toBe(0)
  })

  it('shows the start of what is longer than the room there is', () => {
    expect(panToShow(700, 1500, 0, 800, 48)).toBe(-652)
    expect(panToShow(-300, 600, 0, 800, 48)).toBe(348)
  })

  it('takes for the view what a panel over the board leaves clear', () => {
    // no panel, or one beside the board
    expect(clearSpan(60, 860, 'left')).toEqual({ from: 0, size: 800 })
    expect(clearSpan(400, 1200, 'left', 0, 400)).toEqual({ from: 0, size: 800 })
    // over the left of it, more than half of it
    expect(clearSpan(0, 600, 'left', 0, 413)).toEqual({ from: 413, size: 187 })
    // docked left but set in from the edge, over a tool rail: only what is past the panel
    expect(clearSpan(0, 600, 'left', 250, 560)).toEqual({ from: 560, size: 40 })
    // over the right of it
    expect(clearSpan(0, 600, 'right', 238, 600)).toEqual({ from: 0, size: 238 })
  })
})
