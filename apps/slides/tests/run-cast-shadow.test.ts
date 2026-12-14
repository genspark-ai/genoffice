import { describe, it, expect } from 'vitest'
import { runCastShadow } from '../src/renderer/konva-adapter'

describe('runCastShadow', () => {
  const shadow = {
    color: '#00000052',
    blurPx: 6,
    offsetX: -5,
    offsetY: -15,
    scaleY: 0.3,
    skewXDeg: -30,
    algn: 'bl',
  }
  const { matrix } = runCastShadow(shadow, 200, 40)
  const at = (x: number, y: number) => [
    matrix[0] * x + matrix[2] * y + matrix[4],
    matrix[1] * x + matrix[3] * y + matrix[5],
  ]

  it('holds the bottom-left of the line box and moves it by the offset', () => {
    const [x, y] = at(0, 48)
    expect(x).toBeCloseTo(-5)
    expect(y).toBeCloseTo(33)
  })

  it('squashes the run toward that edge and slants it', () => {
    const [x, y] = at(0, 0)
    expect(y).toBeCloseTo(33 - 0.3 * 48)
    expect(x).toBeCloseTo(-5 + Math.tan(Math.PI / 6) * 48)
  })
})
