import { describe, it, expect } from 'vitest'
import { arrowMove, scaleAboutCenter } from '../src/renderer/arrow-keys'

describe('arrow keys on a selected object', () => {
  // PowerPoint, 6 pt grid: an object from 30.548 to 204.788 pt went to 35.76, 41.76, 47.76
  it('moving right puts the right edge on the next grid line, then steps one grid at a time', () => {
    let left = 30.548
    const width = 174.24
    const seen: number[] = []
    for (let press = 0; press < 3; press++) {
      left += arrowMove(left, left + width, 1, 6, 0.837)
      seen.push(Number(left.toFixed(2)))
    }
    expect(seen).toEqual([35.76, 41.76, 47.76])
  })

  it('moving down leads with the bottom edge, moving up or left with the top or left one', () => {
    expect(arrowMove(132.66, 263.34, 1, 6, 1)).toBeCloseTo(0.66)
    expect(arrowMove(133.32, 264, 1, 6, 1)).toBeCloseTo(6)
    expect(arrowMove(132.66, 263.34, -1, 6, 1)).toBeCloseTo(-0.66)
    expect(arrowMove(132, 263.34, -1, 6, 1)).toBeCloseTo(-6)
  })

  it('without a grid a press is one screen pixel', () => {
    expect(arrowMove(10, 20, 1, null, 0.837)).toBe(0.837)
    expect(arrowMove(10, 20, -1, null, 0.837)).toBe(-0.837)
  })

  // PowerPoint: 144 x 108 at (38.51, 144) became 158.4 x 118.8 at (31.31, 138.6)
  it('Shift scales by a tenth about the centre, and the other way back to where it was', () => {
    const grown = scaleAboutCenter({ x: 38.51, y: 144, w: 144, h: 108 }, true)
    expect(grown.w).toBeCloseTo(158.4)
    expect(grown.h).toBeCloseTo(118.8)
    expect(grown.x).toBeCloseTo(31.31)
    expect(grown.y).toBeCloseTo(138.6)
    const back = scaleAboutCenter(grown, false)
    expect(back.w).toBeCloseTo(144)
    expect(back.x).toBeCloseTo(38.51)
  })

  // PowerPoint, a 144 x 72 pt shape at 36, 36: Shift+Up gave 36, 32.4, 144, 79.2 and then
  // Shift+Left 42.5455, 32.4, 130.909, 79.2
  it('Shift+Up changes the height alone and Shift+Left the width alone, about the centre', () => {
    const up = scaleAboutCenter({ x: 36, y: 36, w: 144, h: 72 }, true, 'h')
    expect([up.x, up.y, up.w]).toEqual([36, expect.closeTo(32.4), 144])
    expect(up.h).toBeCloseTo(79.2)
    const left = scaleAboutCenter(up, false, 'w')
    expect(left.x).toBeCloseTo(42.5455, 3)
    expect(left.w).toBeCloseTo(130.909, 3)
    expect([left.y, left.h]).toEqual([up.y, up.h])
    // the opposite keys take each step back
    const back = scaleAboutCenter(scaleAboutCenter(left, true, 'w'), false, 'h')
    expect(back.x).toBeCloseTo(36)
    expect(back.y).toBeCloseTo(36)
    expect(back.w).toBeCloseTo(144)
    expect(back.h).toBeCloseTo(72)
  })
})
