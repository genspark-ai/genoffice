import type { Point } from '../shared/board'
import { zoomAt, type Camera } from './geometry'

export interface Wheel {
  deltaX: number
  deltaY: number
  deltaMode: number
  // what the browser reports beside the deltas, in its older unit
  wheelDeltaY?: number
  ctrlKey: boolean
  metaKey: boolean
  shiftKey: boolean
}

/**
 * Whether a turn comes from the notched wheel of a mouse rather than two fingers on a trackpad.
 * A trackpad's older figure is exactly three times the distance its fingers went. A wheel's is
 * not: it goes by notches of 120, and on a Mac its distance is never a whole number.
 */
export function fromMouse(event: Wheel, mac: boolean): boolean {
  if (event.deltaMode !== 0) return true
  const old = event.wheelDeltaY ?? 0
  if (event.deltaX !== 0 || !old || Math.abs(old + 3 * event.deltaY) < 1e-6) return false
  return old % 120 === 0 || (mac && !Number.isInteger(event.deltaY))
}

/**
 * The view after a turn: two fingers carry the board along; a pinch (which arrives with Ctrl
 * held), Cmd or Ctrl, and the wheel of a mouse zoom about the pointer; Shift goes sideways.
 */
export function wheeled(camera: Camera, event: Wheel, at: Point, mac: boolean): Camera {
  // a pinch comes in small steps, a notch turned with Ctrl held in one large one
  if (event.ctrlKey)
    return zoomAt(
      camera,
      at,
      camera.zoom * Math.exp(-Math.max(-25, Math.min(25, event.deltaY)) * 0.01),
    )
  if (event.metaKey || (!event.shiftKey && fromMouse(event, mac)))
    return zoomAt(camera, at, camera.zoom * Math.exp(-event.deltaY * 0.0015))
  if (event.shiftKey) return { ...camera, x: camera.x - (event.deltaX || event.deltaY) }
  return { ...camera, x: camera.x - event.deltaX, y: camera.y - event.deltaY }
}
