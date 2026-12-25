import { describe, expect, it } from 'vitest'
import { rotationUnderFlips } from '../src/renderer/flip-transform'

describe('rotationUnderFlips', () => {
  it('leaves the turn alone when the scale signs are the flips of the model', () => {
    expect(rotationUnderFlips(30, 1.2, 1, false, false)).toBe(30)
    expect(rotationUnderFlips(-180, -1.2, 1, true, false)).toBe(-180)
    expect(rotationUnderFlips(45, 1, -2, false, true)).toBe(45)
  })

  it('reads a half turn with the other mirror as the flip of the model', () => {
    // a shape flipped left to right, sized by a handle: Konva hands back -180 and a negative scaleY
    expect(rotationUnderFlips(-180, 1.25, -1, true, false)).toBe(0)
    expect(rotationUnderFlips(180, 1.25, -1, true, false)).toBe(0)
    expect(rotationUnderFlips(-150, 1, -1, true, false)).toBe(30)
    expect(rotationUnderFlips(150, 1, -1, true, false)).toBe(-30)
    expect(rotationUnderFlips(-179.9999999, 1, -1, true, false)).toBe(0)
    // flipped top to bottom, handed back as a half turn mirrored left to right
    expect(rotationUnderFlips(90, -1, 1, false, true)).toBe(-90)
    // both flips, handed back as a plain half turn
    expect(rotationUnderFlips(180, 1, 1, true, true)).toBe(0)
  })

  it('gives the matrix on screen back for any reading Konva can hand over', () => {
    const matrix = (deg: number, sx: number, sy: number) => {
      const r = (deg * Math.PI) / 180
      return [Math.cos(r) * sx, Math.sin(r) * sx, -Math.sin(r) * sy, Math.cos(r) * sy]
    }
    for (const [flipH, flipV] of [
      [false, false],
      [true, false],
      [false, true],
      [true, true],
    ])
      for (const turn of [0, 30, 135, -90])
        // sized as it lies, or with a corner taken through the frame: both signs change
        for (const through of [1, -1]) {
          const drawn = matrix(turn, (flipH ? -1 : 1) * through, (flipV ? -1 : 1) * through)
          // Konva's reading: scaleX positive, the mirror on scaleY
          const det = drawn[0] * drawn[3] - drawn[1] * drawn[2]
          const konvaTurn = (Math.atan2(drawn[1], drawn[0]) * 180) / Math.PI
          const model = rotationUnderFlips(konvaTurn, 1, det, flipH, flipV)
          const saved = matrix(model, flipH ? -1 : 1, flipV ? -1 : 1)
          saved.forEach((v, i) => expect(v).toBeCloseTo(drawn[i], 6))
        }
  })

  it('keeps the turn when only one axis disagrees: the handle was dragged through the frame', () => {
    expect(rotationUnderFlips(20, -1, 1, false, false)).toBe(20)
    expect(rotationUnderFlips(20, 1, 1, true, false)).toBe(20)
  })
})
