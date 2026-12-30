import {
  MAX_PAGES,
  MAX_PAGE_OBJECTS,
  type Board,
  type Page,
  type Point,
  type Shape,
} from '../../shared/board'
import { followConnectors } from '../connectors'
import { bounds } from '../geometry'
import { asMindMaps } from '../mind-map'
import { drawioPages, type PictureReader } from './drawio'
import { excalidrawShapes } from './excalidraw'
import { mermaidShapes, pastesAsMermaid } from './mermaid'
import {
  OUTLINE_FILE_RE,
  holdsMindMap,
  mindMapPages,
  mindMapSheets,
  outlineSheets,
  xmindSheets,
  type MindMapSheet,
} from './mind-map-file'
import { decoded } from './text'
import { isZip } from './zip'

export const DIAGRAM_FILE_RE =
  /\.(?:mmd|mermaid|drawio|dio|excalidraw|xmind|mm|opml|md|markdown|txt)$/i
export const DIAGRAM_ACCEPT =
  '.mmd,.mermaid,.drawio,.dio,.excalidraw,.xmind,.mm,.opml,.md,.markdown,.txt'
export const MAX_DIAGRAM_BYTES = 16 * 1024 * 1024
const MAX_PASTED = 400_000
const REACH = 1e7

// the objects with their top left corner at `at`; nothing when they cannot all be on a board there
function placed(drawn: Shape[], at: Point): Shape[] | undefined {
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

// a file as it was picked: what kind of drawing it is may show in its bytes or in its name
export interface DiagramFile {
  name: string
  bytes: Uint8Array
}

export interface DiagramPage {
  name?: string
  shapes: Shape[]
}

// a draw.io drawing that is a mind map comes in as one, to go on with as one
async function marked(read: ReturnType<typeof drawioPages>): ReturnType<typeof drawioPages> {
  const drawn = await read
  return (
    drawn && {
      ...drawn,
      pages: drawn.pages.map((page) => ({ ...page, shapes: asMindMaps(page.shapes) })),
    }
  )
}

/**
 * A Mermaid, draw.io or Excalidraw diagram, or a mind map from XMind, FreeMind or an outline,
 * as board objects with their top left corner at `at`; told apart by what the source holds,
 * and an outline of plain words by the name of its file. A draw.io file gives a page for each
 * of its own and an XMind file one for each sheet, up to `most`, and `more` when it has others.
 */
export async function importDiagramPages(
  source: string | DiagramFile,
  at: Point,
  id: () => string,
  readPicture?: PictureReader,
  most?: number,
): Promise<{ pages: DiagramPage[]; more: boolean; left?: number } | undefined> {
  const file = typeof source === 'string' ? undefined : source
  const one = (shapes: Shape[] | undefined) =>
    shapes?.length ? { pages: [{ shapes }], more: false, left: 0 } : undefined
  const mapped = (sheets: MindMapSheet[] | undefined) => sheets && mindMapPages(sheets, id, most)
  const outlined = file && OUTLINE_FILE_RE.test(file.name)
  const written = async (text: string) => {
    const body = text.replace(/^\uFEFF/, '').trimStart()
    // a mind map that cannot be read is no other drawing, and no outline of its own markup
    if (holdsMindMap(body)) return mapped(mindMapSheets(body, file?.name))
    const drawn = body.startsWith('{')
      ? one(excalidrawShapes(body, id))
      : body.startsWith('<')
        ? await marked(drawioPages(body, id, readPicture, most))
        : // notes that open with `Graph` or `Mindmap` are an outline, as they are words when pasted
          !outlined || pastesAsMermaid(body)
          ? one(mermaidShapes(body, id))
          : undefined
    return drawn ?? (outlined ? mapped(outlineSheets(body, file!.name)) : undefined)
  }
  const read = !file
    ? await written(source as string)
    : isZip(file.bytes)
      ? mapped(await xmindSheets(file.bytes))
      : await written(decoded(file.bytes))
  if (!read) return
  const pages = read.pages.flatMap((page): DiagramPage[] => {
    const shapes = placed(page.shapes, at)
    return shapes ? [{ ...page, shapes }] : []
  })
  return pages.length ? { pages, more: read.more, left: 'left' in read ? read.left : 0 } : undefined
}

/**
 * The board with a diagram on it: one page is added to `on`, and so is the first of several
 * where `on` is empty, the rest each a page after it. Several pages stay apart from what `on`
 * holds, as draw.io keeps them. `page` is where the diagram starts, `shapes` what came onto it,
 * and `left` counts the pages the board had no room for. Nothing when none could be kept.
 */
export function withDiagramPages(
  board: Board,
  on: Page,
  read: DiagramPage[],
  id: () => string,
): { board: Board; page: string; shapes: Shape[]; left: number } | undefined {
  const several = read.length > 1
  // of several, a page too full for any page is left out and the rest still come
  const fits = several ? read.filter((item) => item.shapes.length <= MAX_PAGE_OBJECTS) : read
  const apart = several && on.shapes.length > 0
  const first = apart ? undefined : fits[0]
  const rest = apart ? fits : fits.slice(1)
  if (first && on.shapes.length + first.shapes.length > MAX_PAGE_OBJECTS) return
  const added = rest
    .slice(0, MAX_PAGES - board.pages.length)
    .map((item): Page => ({ id: id(), ...item }))
  if (!first && !added.length) return
  const here: Page = first
    ? {
        ...on,
        // an empty page takes the name of the page it is given, where the file has others
        ...(several && !on.name && first.name ? { name: first.name } : {}),
        shapes: followConnectors([...on.shapes, ...first.shapes]),
      }
    : on
  const pages = board.pages.flatMap((item) => (item === on ? [here, ...added] : [item]))
  return {
    board: { ...board, pages },
    page: first ? on.id : added[0].id,
    shapes: first ? first.shapes : added[0].shapes,
    left: read.length - (first ? 1 : 0) - added.length,
  }
}

/** The diagram as the objects of one page: the first page of a draw.io file. */
export async function importDiagram(
  source: string | DiagramFile,
  at: Point,
  id: () => string,
  readPicture?: PictureReader,
): Promise<Shape[] | undefined> {
  return (await importDiagramPages(source, at, id, readPicture, 1))?.pages[0].shapes
}

/** Pasted text that is a Mermaid diagram the board can draw. */
export function pastedDiagram(text: string): boolean {
  return text.length <= MAX_PASTED && pastesAsMermaid(text.replace(/^\uFEFF/, ''))
}
