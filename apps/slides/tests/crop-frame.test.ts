/** The crop frame of a turned or flipped picture, on the slide or in a group: where it is shown and what the picture's box becomes. */
import { describe, expect, it } from 'vitest'
import {
  frameChange,
  groupMatrix,
  isIdentity,
  moveBack,
  multiply,
  reframedBox,
  resizedFrame,
  srcRectFromRect,
  turnMatrix,
  type Matrix,
} from '../src/renderer/crop-frame'

const at = (m: Matrix, x: number, y: number): [number, number] => [
  m[0] * x + m[2] * y + m[4],
  m[1] * x + m[3] * y + m[5],
]
const near = (got: [number, number], want: [number, number]) => {
  expect(got[0]).toBeCloseTo(want[0], 6)
  expect(got[1]).toBeCloseTo(want[1], 6)
}
const box = (x: number, y: number, w: number, h: number, rotationDeg = 0, flipH = false) => ({
  x,
  y,
  w,
  h,
  rotationDeg,
  flipH,
  flipV: false,
})

describe('where the crop frame is shown', () => {
  it('an upright picture on the slide needs no matrix', () => {
    expect(isIdentity(turnMatrix(box(10, 20, 100, 50)))).toBe(true)
  })

  it('a quarter turn takes the top-left corner to the top-right of the turned picture', () => {
    const m = turnMatrix(box(0, 0, 200, 100, 90))
    near(at(m, 0, 0), [150, -50])
    near(at(m, 100, 50), [100, 50])
  })

  it('a flip mirrors about the centre', () => {
    near(at(turnMatrix(box(100, 0, 200, 100, 0, true)), 100, 10), [300, 10])
  })

  it('a member goes through its own turn, then the group it is in, then the group that one is in', () => {
    const inner = box(20, 10, 100, 100, 90)
    const outer = box(300, 200, 400, 300, 0, true)
    const member = box(10, 10, 40, 20, 0)
    const m = multiply(groupMatrix(outer), multiply(groupMatrix(inner), turnMatrix(member)))
    // member corner (10,10) → inner group px, turned a quarter about (50,50) → (90,10), at (110,20) in the outer
    near(at(groupMatrix(inner), 10, 10), [110, 20])
    // outer is mirrored about its centre x = 500: 300 + 110 → 590
    near(at(m, 10, 10), [590, 220])
  })

  it('a drag on the slide is read along the axes of the picture', () => {
    const m = turnMatrix(box(0, 0, 200, 100, 90))
    near(moveBack(m, 0, 10), [10, 0])
    near(moveBack(turnMatrix(box(0, 0, 200, 100, 0, true)), 10, 0), [-10, 0])
  })
})

describe('the box after the crop', () => {
  it('is the frame itself for an upright picture', () => {
    const next = { x: 30, y: 20, w: 50, h: 50 }
    expect(reframedBox(box(10, 20, 100, 50), next)).toBe(next)
  })

  it.each([
    ['turned 90', box(40, 60, 200, 100, 90)],
    ['turned 30', box(40, 60, 200, 100, 30)],
    ['flipped', box(40, 60, 200, 100, 0, true)],
    ['turned and flipped', box(40, 60, 200, 100, 200, true)],
  ])('%s: what is kept stays where it was on the slide', (_name, b) => {
    const next = { x: b.x + 50, y: b.y + 10, w: 100, h: 60 }
    const after = reframedBox(b, next)
    expect(after.w).toBe(100)
    expect(after.h).toBe(60)
    const before = turnMatrix(b)
    const then = turnMatrix({ ...b, ...after })
    near(at(then, after.x, after.y), at(before, next.x, next.y))
    near(at(then, after.x + after.w, after.y + after.h), at(before, next.x + 100, next.y + 60))
  })

  it('the change of a member is sent as fractions of its present frame', () => {
    expect(frameChange({ x: 10, y: 20, w: 100, h: 50 }, { x: 35, y: 20, w: 50, h: 50 })).toEqual({
      l: 0.25,
      t: 0,
      w: 0.5,
      h: 1,
    })
  })
})

describe('a crop frame wider than the image (after Fit)', () => {
  // a 100 x 100 image centred in a 200 x 100 frame
  const full = { x: 50, y: 0, w: 100, h: 100 }

  it('reads the empty margins as negative sides', () => {
    expect(srcRectFromRect(full, 0, 0, 200, 100)).toEqual({ l: -0.5, t: 0, r: -0.5, b: 0 })
    // dragged in to the image on the left only
    expect(srcRectFromRect(full, 50, 0, 150, 100)).toEqual({ l: 0, t: 0, r: -0.5, b: 0 })
  })

  it('a handle takes a side past the edge of the image, which leaves a negative crop there', () => {
    const start = { x: 50, y: 0, w: 100, h: 100 }
    const wider = resizedFrame('e', start, 80, 30)
    expect(wider).toEqual({ x: 50, y: 0, w: 180, h: 100 })
    expect(srcRectFromRect(full, wider.x, wider.y, wider.w, wider.h).r).toBeCloseTo(-0.8, 9)
    expect(resizedFrame('nw', start, -70, -40)).toEqual({ x: -20, y: -40, w: 170, h: 140 })
    // only the frame's own size has a floor
    expect(resizedFrame('w', start, 500, 0)).toEqual({ x: 130, y: 0, w: 20, h: 100 })
    expect(resizedFrame('s', start, 0, -500)).toEqual({ x: 50, y: 0, w: 100, h: 20 })
  })

  it('an image dragged wholly out from under the frame crops past 100% on one side', () => {
    const moved = { ...full, x: full.x + 700 }
    const rect = srcRectFromRect(moved, 50, 0, 100, 100)
    expect(rect.l).toBeCloseTo(-7, 9)
    expect(rect.r).toBeCloseTo(7, 9)
    expect(1 - rect.l - rect.r).toBeCloseTo(1, 9)
  })
})
