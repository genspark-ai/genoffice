import type { Point, Shape } from '../shared/board'
import { pasteOffset } from './context-menu'

/** The words of copied objects, as they go to the system clipboard beside them. */
export function copiedText(shapes: readonly Shape[]): string {
  return shapes.map((item) => ('text' in item ? item.text : '')).join('\n')
}

/** Whether a paste means the copied objects: the system clipboard still holds their words, or none. */
export function pastesObjects(text: string | undefined, shapes: readonly Shape[]): boolean {
  return shapes.length > 0 && (!text || text === copiedText(shapes))
}

/**
 * How far objects from another board move to sit centred on `at`, stepping aside while an
 * object of the same size already lies there; a pool keeps its own spacing.
 */
export function arrivalOffset(
  shapes: readonly Shape[],
  items: readonly Shape[],
  at: Point,
): Point | undefined {
  let offset = pasteOffset(items, at)
  if (!offset) return
  const [first] = items
  const taken = ({ x, y }: Point) =>
    shapes.some(
      (shape) =>
        shape.x === first.x + x &&
        shape.y === first.y + y &&
        shape.width === first.width &&
        shape.height === first.height,
    )
  while (taken(offset)) offset = { x: offset.x + 24, y: offset.y + 24 }
  return offset
}
