import { describe, expect, it } from 'vitest'
import { worldPoint } from '../src/renderer/geometry'
import { fromMouse, wheeled, type Wheel } from '../src/renderer/wheel'

const turn = (over: Partial<Wheel>): Wheel => ({
  deltaX: 0,
  deltaY: 0,
  deltaMode: 0,
  ctrlKey: false,
  metaKey: false,
  shiftKey: false,
  ...over,
})
const camera = { x: 40, y: -20, zoom: 1.5 }
const at = { x: 300, y: 200 }

describe('the wheel on the board', () => {
  it('carries the board along under two fingers', () => {
    const swipe = turn({ deltaX: 12, deltaY: -30, wheelDeltaY: 90 })
    expect(wheeled(camera, swipe, at, true)).toEqual({ x: 28, y: 10, zoom: 1.5 })
    const down = turn({ deltaY: 40, wheelDeltaY: -120 })
    expect(wheeled(camera, down, at, true)).toEqual({ x: 40, y: -60, zoom: 1.5 })
  })

  it('zooms about the pointer on a pinch, and with Cmd held', () => {
    for (const event of [
      turn({ deltaY: -5, ctrlKey: true }),
      turn({ deltaY: -40, wheelDeltaY: 120, metaKey: true }),
    ]) {
      const view = wheeled(camera, event, at, true)
      expect(view.zoom).toBeGreaterThan(camera.zoom)
      const held = worldPoint(at, view)
      expect(held.x).toBeCloseTo(worldPoint(at, camera).x)
      expect(held.y).toBeCloseTo(worldPoint(at, camera).y)
    }
  })

  it('zooms with the wheel of a mouse', () => {
    const windows = turn({ deltaY: 100, wheelDeltaY: -120 })
    const mac = turn({ deltaY: 4.000244140625, wheelDeltaY: -120 })
    expect(fromMouse(windows, false)).toBe(true)
    expect(fromMouse(mac, true)).toBe(true)
    expect(wheeled(camera, windows, at, false).zoom).toBeLessThan(camera.zoom)
  })

  it('goes sideways with Shift held', () => {
    const event = turn({ deltaY: 100, wheelDeltaY: -120, shiftKey: true })
    expect(wheeled(camera, event, at, false)).toEqual({ x: -60, y: -20, zoom: 1.5 })
  })
})
