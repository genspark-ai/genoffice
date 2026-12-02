import { describe, expect, it } from 'vitest'
import { planeAffine } from '../src/scene3d'

describe('planeAffine', () => {
  it('a flat camera leaves the plane as it is', () => {
    expect(planeAffine({ cameraPreset: 'orthographicFront' })).toBeNull()
    expect(planeAffine({ cameraPreset: 'perspectiveFront' })).toBeNull()
    expect(planeAffine({ cameraPreset: 'noSuchCamera' })).toBeNull()
  })

  it('a turn about the vertical axis narrows the plane and keeps its height', () => {
    const m = planeAffine({
      cameraPreset: 'orthographicFront',
      cameraRot: { lat: 0, lon: 60 * 60000, rev: 0 },
    })!
    expect(m.a).toBeCloseTo(0.5)
    expect(m.d).toBeCloseTo(1)
    expect(m.b).toBeCloseTo(0)
    expect(m.c).toBeCloseTo(0)
  })

  it('an isometric preset both narrows and leans the plane', () => {
    const m = planeAffine({ cameraPreset: 'isometricLeftDown' })!
    expect(Math.abs(m.a)).toBeLessThan(1)
    expect(Math.abs(m.b)).toBeGreaterThan(0.1)
    expect(m.a * m.d - m.b * m.c).toBeGreaterThan(0)
  })
})
