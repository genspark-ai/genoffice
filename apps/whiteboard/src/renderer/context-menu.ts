import type { Point, Shape } from '../shared/board'
import { withGroups } from './arrange'
import { bounds } from './geometry'

interface Size {
  width: number
  height: number
}

/** What a right-click leaves selected: the selection it lands in, else the object under it. */
export function menuSelection(
  shapes: readonly Shape[],
  selection: ReadonlySet<string>,
  hit?: string,
  onHandle = false,
): ReadonlySet<string> {
  if (!hit || !shapes.some((shape) => shape.id === hit)) return onHandle ? selection : new Set()
  return selection.has(hit) ? selection : withGroups(shapes, [hit])
}

/** The menu's corner: at the pointer, pulled back inside the workspace when it would overflow. */
export function menuPlace(at: Point, menu: Size, room: Size, margin = 8): Point {
  const fit = (start: number, length: number, limit: number) =>
    Math.max(margin, Math.min(start, limit - length - margin))
  return { x: fit(at.x, menu.width, room.width), y: fit(at.y, menu.height, room.height) }
}

/** How far pasted objects move to sit centred on the pointer; a pool keeps its own spacing. */
export function pasteOffset(items: readonly Shape[], at: Point): Point | undefined {
  if (!items.length || items.some((item) => item.type === 'lane' || item.type === 'pool')) return
  const box = bounds(items)
  return {
    x: Math.round(at.x - box.x - box.width / 2),
    y: Math.round(at.y - box.y - box.height / 2),
  }
}

/** Whether the pointer still rests where it went down: a long-press, not a drag under way. */
export function pressHeld(down: Point, at: Point): boolean {
  return Math.hypot(at.x - down.x, at.y - down.y) < 6
}

/** A row runs from the keyboard, or from a click whose press began on the menu itself. */
export function rowChosen(clicks: number, pressedOnMenu: boolean): boolean {
  return clicks === 0 || pressedOnMenu
}
