import type { Point, Shape } from '../../shared/board'
import { followConnectors } from '../connectors'
import { bounds } from '../geometry'
import { drawioShapes, type PictureReader } from './drawio'
import { excalidrawShapes } from './excalidraw'
import { mermaidShapes, pastesAsMermaid } from './mermaid'

export const DIAGRAM_FILE_RE = /\.(?:mmd|mermaid|drawio|dio|excalidraw)$/i
export const DIAGRAM_ACCEPT = '.mmd,.mermaid,.drawio,.dio,.excalidraw'
export const MAX_DIAGRAM_BYTES = 16 * 1024 * 1024
const MAX_PASTED = 400_000
const REACH = 1e7

/**
 * A Mermaid, draw.io or Excalidraw diagram as board objects with their top left corner at
 * `at`; told apart by what the text holds, not by the name of its file.
 */
export async function importDiagram(
  source: string,
  at: Point,
  id: () => string,
  readPicture?: PictureReader,
): Promise<Shape[] | undefined> {
  const body = source.replace(/^\uFEFF/, '').trimStart()
  const drawn = body.startsWith('{')
    ? excalidrawShapes(body, id)
    : body.startsWith('<')
      ? await drawioShapes(body, id, readPicture)
      : mermaidShapes(body, id)
  if (!drawn?.length) return
  // measured with its connectors routed, as the board will route them
  const shapes = followConnectors(drawn)
  const box = bounds(shapes)
  // a turned shape is stored by its corner before the turn, which may lie outside what shows
  const lo = (axis: 'x' | 'y') => Math.min(box[axis], ...shapes.map((shape) => shape[axis]))
  const hi = (axis: 'x' | 'y', size: 'width' | 'height') =>
    Math.max(box[axis] + box[size], ...shapes.map((shape) => shape[axis] + shape[size]))
  // what shows goes to the point, or as near as leaves all of it on the board, by whole
  // steps that never overshoot
  const shift = (by: number, from: number, till: number) => {
    const least = Math.ceil(-REACH - from)
    const most = Math.floor(REACH - till)
    return least > most ? undefined : Math.max(least, Math.min(Math.round(by), most))
  }
  const dx = shift(at.x - box.x, lo('x'), hi('x', 'width'))
  const dy = shift(at.y - box.y, lo('y'), hi('y', 'height'))
  if (dx === undefined || dy === undefined) return
  return shapes.map((shape) => ({ ...shape, x: shape.x + dx, y: shape.y + dy }))
}

/** Pasted text that is a Mermaid diagram the board can draw. */
export function pastedDiagram(text: string): boolean {
  return text.length <= MAX_PASTED && pastesAsMermaid(text.replace(/^\uFEFF/, ''))
}
