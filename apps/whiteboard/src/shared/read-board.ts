import { followConnectors } from '../renderer/connectors'
import { bounds } from '../renderer/geometry'
import { branched } from '../renderer/mind-map'
import {
  MAX_PAGES,
  boardSchema,
  boardV1Schema,
  type Board,
  type BoardV1,
  type Shape,
} from './board'

type PageFrame = Extract<Shape, { type: 'frame' }>

// left to right, as the pages of a Visio drawing were laid on a board without pages
const pageFrames = (shapes: readonly Shape[]): PageFrame[] =>
  shapes
    .filter((shape): shape is PageFrame => shape.type === 'frame' && shape.page === true)
    .sort((a, b) => a.x - b.x || a.y - b.y)
    .slice(0, MAX_PAGES)

const away = (page: PageFrame, x: number, y: number) =>
  Math.hypot(
    Math.max(page.x - x, 0, x - (page.x + page.width)),
    Math.max(page.y - y, 0, y - (page.y + page.height)),
  )

// an object off every frame goes with the nearest
function shapesByFrame(shapes: readonly Shape[], frames: readonly PageFrame[]): Shape[][] {
  const held: Shape[][] = frames.map(() => [])
  const own = new Set<Shape>(frames)
  for (const shape of shapes) {
    if (own.has(shape)) continue
    const box = bounds([shape])
    const x = box.x + box.width / 2
    const y = box.y + box.height / 2
    let nearest = 0
    frames.forEach((frame, index) => {
      if (away(frame, x, y) < away(frames[nearest], x, y)) nearest = index
    })
    held[nearest].push(shape)
  }
  return held
}

/**
 * A board saved before boards had pages, as one with them: its page frames become its pages,
 * each with what lay on it. The same board gives the same pages each time it is read.
 */
export function pagedBoard(old: BoardV1): Board {
  const { shapes, lineJumps, title } = old
  const jumps = lineJumps ? { lineJumps } : {}
  const frames = pageFrames(shapes)
  const pages = frames.length
    ? shapesByFrame(shapes, frames).map((held, index) => {
        const frame = frames[index]
        const name = frame.text.trim().slice(0, 100)
        return {
          id: `page-${index + 1}`,
          ...(name ? { name } : {}),
          ...jumps,
          size: { width: frame.width, height: frame.height },
          // an end attached to an object on another page is left loose
          shapes: followConnectors(
            held.map((shape) => ({ ...shape, x: shape.x - frame.x, y: shape.y - frame.y })),
          ),
        }
      })
    : undefined
  const whole = { format: 'genoffice-whiteboard', version: 2, title }
  // measured from its frame, an object far off it can leave the board: that board stays one page
  const split = pages && boardSchema.safeParse({ ...whole, pages })
  return split?.success
    ? split.data
    : boardSchema.parse({ ...whole, pages: [{ id: 'page-1', ...jumps, shapes }] })
}

/** The board a file holds, whichever version wrote it; throws on anything else. */
export function readBoard(value: unknown): Board {
  const version = (value as { version?: unknown } | null)?.version
  return withBranches(
    version === 1 ? pagedBoard(boardV1Schema.parse(value)) : boardSchema.parse(value),
  )
}

/** The board with the branches of its mind maps marked, found by their look where they are not. */
export function withBranches(board: Board): Board {
  if (board.branches) return board
  const { pages, ...head } = board
  return {
    ...head,
    branches: true,
    pages: pages.map((page) => ({ ...page, shapes: branched(page.shapes) })),
  }
}
