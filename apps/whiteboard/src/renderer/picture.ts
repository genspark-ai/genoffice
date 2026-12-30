import type { Shape } from '../shared/board'
import type { Box } from './geometry'
import { drawnBounds } from './shape-layout'
import { withPoolLinks } from './swimlanes'

const MARGIN = 32
const MAX_SIDE = 4096

/** The area a picture of `shapes` shows, centred on them, and its size in pixels: never past 4096 a side. */
export function pictureFrame(
  shapes: readonly Shape[],
): Box & { pixelWidth: number; pixelHeight: number } {
  const box = drawnBounds(shapes)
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

export interface Picture {
  markup: string
  pixelWidth: number
  pixelHeight: number
}

/** A picture of `shapes` on white, from the nodes they are drawn as. */
export function pictureOf(shapes: readonly Shape[], drawn: readonly Element[]): Picture {
  const frame = pictureFrame(shapes)
  const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg')
  svg.setAttribute('viewBox', `${frame.x} ${frame.y} ${frame.width} ${frame.height}`)
  svg.setAttribute('width', String(frame.pixelWidth))
  svg.setAttribute('height', String(frame.pixelHeight))
  const background = document.createElementNS(svg.namespaceURI!, 'rect')
  background.setAttribute('x', String(frame.x))
  background.setAttribute('y', String(frame.y))
  background.setAttribute('width', String(frame.width))
  background.setAttribute('height', String(frame.height))
  background.setAttribute('fill', 'white')
  svg.append(background, ...drawn.map(authoredCopy))
  return {
    markup: new XMLSerializer().serializeToString(svg),
    pixelWidth: frame.pixelWidth,
    pixelHeight: frame.pixelHeight,
  }
}
