import { randomUUID } from 'node:crypto'
import { basename, extname } from 'node:path'
import { VsdxError, readVsdx, writeVsdx } from '@genoffice/vsdx-reader'
import { boardToVisio } from '../../../../apps/whiteboard/src/main/board-to-visio'
import { undrawnPictures, visioToBoard } from '../../../../apps/whiteboard/src/main/visio-to-board'
import { xmindFile } from '../../../../apps/whiteboard/src/renderer/export/xmind'
import {
  MAX_DIAGRAM_BYTES,
  importDiagramPages,
} from '../../../../apps/whiteboard/src/renderer/import/import-diagram'
import { MAX_PAGES, boardSchema } from '../../../../apps/whiteboard/src/shared/board'
import { withBranches } from '../../../../apps/whiteboard/src/shared/read-board'
import { MAX_VISIO_BYTES } from '../../../../apps/whiteboard/src/shared/visio'
import { CliError, EXIT } from '../result'
import { blankBoard, boardSummary, openBoard, saveBoard, type Board } from './whiteboard'

/** Drawings of other apps the board reads, by extension. */
export const DRAWING_SOURCES = [
  'xmind',
  'mm',
  'opml',
  'drawio',
  'dio',
  'excalidraw',
  'mmd',
  'mermaid',
  'vsdx',
  'vsdm',
] as const
/** What a board is written as for other apps. */
export const BOARD_TARGETS = ['xmind', 'vsdx'] as const

export interface Converted {
  bytes: Uint8Array
  detail: Record<string, unknown>
}

const titleOf = (path: string) => basename(path, extname(path))

function capped(bytes: Uint8Array, cap: number, path: string): void {
  if (bytes.length <= cap) return
  throw new CliError(
    EXIT.file,
    `${path}: ${bytes.length} bytes exceeds the ${cap} byte limit for this kind of drawing`,
    { bytes: bytes.length, cap },
    { reason: 'resource_limit' },
  )
}

const unread = (path: string, what: string, suggestion?: string) =>
  new CliError(EXIT.conversion, `${path}: ${what}`, undefined, suggestion ? { suggestion } : {})

async function fromVisio(bytes: Uint8Array, path: string): Promise<{ board: Board; left: object }> {
  capped(bytes, MAX_VISIO_BYTES, path)
  const drawing = await readVsdx(bytes).catch((error: unknown) => {
    if (!(error instanceof VsdxError)) throw error
    throw error.code === 'legacy-binary'
      ? unread(path, 'a binary Visio drawing (.vsd)', 'save it as .vsdx in Visio first')
      : unread(path, `not a Visio drawing (${error.code})`)
  })
  const { board, notes } = visioToBoard(drawing, { title: titleOf(path) })
  // a metafile is drawn by the editor when it opens the drawing; here its box stays empty
  const metafiles = undrawnPictures(drawing).length
  return {
    board: withBranches(board),
    left: {
      ...(notes.length ? { notes } : {}),
      ...(metafiles ? { metafilePicturesLeftOut: metafiles } : {}),
    },
  }
}

async function fromDiagram(
  bytes: Uint8Array,
  path: string,
): Promise<{ board: Board; left: object }> {
  capped(bytes, MAX_DIAGRAM_BYTES, path)
  const read = await importDiagramPages(
    { name: basename(path), bytes },
    { x: 0, y: 0 },
    randomUUID,
    undefined,
    MAX_PAGES,
  ).catch(() => undefined)
  const board = boardSchema.safeParse({
    ...blankBoard(titleOf(path)),
    pages: read?.pages.map((page) => ({ id: randomUUID(), ...page })),
  })
  if (!read || !board.success) throw unread(path, 'holds no drawing the whiteboard can read')
  const left = (read.left ?? 0) + (read.more ? 1 : 0)
  return { board: board.data, left: left ? { pagesLeftOut: left } : {} }
}

/** A drawing of another app as a board file. */
export async function drawingToBoard(
  bytes: Uint8Array,
  path: string,
  from: string,
): Promise<Converted> {
  const { board, left } = await (from === 'vsdx' || from === 'vsdm' ? fromVisio : fromDiagram)(
    bytes,
    path,
  )
  const { pages, objects, kinds } = boardSummary(board)
  return {
    bytes: Buffer.from(saveBoard(board), 'utf8'),
    detail: { pages, objects, kinds, ...left },
  }
}

/** A board as an XMind file (its mind maps) or a Visio drawing (everything). */
export async function boardToDrawing(
  bytes: Uint8Array,
  path: string,
  to: (typeof BOARD_TARGETS)[number],
): Promise<Converted> {
  const board = openBoard(bytes, path)
  if (to === 'vsdx') {
    const drawn = boardToVisio(board)
    return {
      bytes: await writeVsdx(drawn.pages, { title: titleOf(path) }),
      detail: {
        pages: drawn.pages.length,
        ...(drawn.skippedPictures ? { picturesLeftOut: drawn.skippedPictures } : {}),
      },
    }
  }
  const made = xmindFile(board.pages, randomUUID)
  if (!made)
    throw new CliError(EXIT.conversion, `${path}: no mind map on this board`, undefined, {
      suggestion:
        'an XMind file holds mind maps only; make one with the "mindmap" op (`genoffice guide whiteboard mindmap`), or convert to vsdx',
    })
  return {
    bytes: made.file,
    detail: { ...(made.left ? { objectsLeftOut: made.left } : {}) },
  }
}
