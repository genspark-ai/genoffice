import type { Shape } from '../shared/board'
import { bounds, type Box } from './geometry'
import { withPoolLinks } from './swimlanes'

const MARGIN = 32
const MAX_SIDE = 4096

/** The area a picture of `shapes` shows, centred on them, and its size in pixels: never past 4096 a side. */
export function pictureFrame(
  shapes: readonly Shape[],
): Box & { pixelWidth: number; pixelHeight: number } {
  const box = bounds(shapes)
  const width = Math.max(320, box.width + MARGIN * 2)
  const height = Math.max(200, box.height + MARGIN * 2)
  const scale = Math.min(1, MAX_SIDE / Math.max(width, height))
  return {
    x: box.x + (box.width - width) / 2,
    y: box.y + (box.height - height) / 2,
    width,
    height,
    pixelWidth: Math.min(MAX_SIDE, Math.ceil(width * scale)),
    pixelHeight: Math.min(MAX_SIDE, Math.ceil(height * scale)),
  }
}

/** What a picture of the selection shows: a lane brings its pool, and the links inside it. */
export function pictureScope(shapes: readonly Shape[], selection: ReadonlySet<string>): Shape[] {
  const ids = withPoolLinks(shapes, selection)
  return shapes.filter((shape) => ids.has(shape.id))
}

// A drawn object as a picture of the board shows it: its authored colours alone, without the
// twins the dark board paints on screen.
export function authoredCopy(node: Element): Element {
  const copy = node.cloneNode(true) as Element
  for (const part of copy.querySelectorAll('[data-dk]')) {
    part.removeAttribute('data-dk')
    part.removeAttribute('style')
  }
  return copy
}
