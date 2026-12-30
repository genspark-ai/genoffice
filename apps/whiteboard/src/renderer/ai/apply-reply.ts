import { applyOps, type RejectedOp } from '../../ops'
import type { Canvas, Point, Shape } from '../../shared/board'
import { followConnectors } from '../connectors'
import { makeReplyShapes, type BoardReply } from './board-assistant'

export interface ReplyOutcome<T extends Canvas = Canvas> {
  board: T
  // what the reply changed or added and is still on the board
  touched: string[]
  // the touched objects and any other that is no longer as it was, such as what a move carried along
  changed: Shape[]
  generated: Shape[]
  rejected: RejectedOp[]
}

/**
 * The board after a reply: its operations first, then its notes or diagram placed at
 * `origin` of the result. Nothing when what it generates does not fit.
 */
export function applyReply<T extends Canvas>(
  board: T,
  reply: BoardReply,
  origin: (shapes: readonly Shape[]) => Point,
  id: () => string,
  alias?: ReadonlyMap<string, string>,
  pages?: readonly string[],
): ReplyOutcome<T> | undefined {
  const ops = reply.ops?.length ? applyOps(board, reply.ops, { id, alias, pages }) : undefined
  const base = ops?.board ?? board
  const generates =
    !ops ||
    reply.groups.length > 0 ||
    Boolean(reply.diagram) ||
    Boolean(reply.sequence) ||
    Boolean(reply.image)
  const generated = generates ? makeReplyShapes(reply, origin(base.shapes), id) : []
  if (generates && (!generated.length || base.shapes.length + generated.length > 5000)) return
  const shapes = generated.length ? followConnectors([...base.shapes, ...generated]) : base.shapes
  const live = new Set(shapes.map((shape) => shape.id))
  const touched = new Set([
    ...(ops?.applied.flatMap((item) => item.ids) ?? []),
    ...generated.map((shape) => shape.id),
  ])
  const before = new Set(board.shapes)
  return {
    board: shapes === board.shapes ? board : { ...base, shapes },
    changed: shapes.filter((shape) => !before.has(shape) || touched.has(shape.id)),
    touched: [...touched].filter((item) => live.has(item)),
    generated,
    rejected: ops?.rejected ?? [],
  }
}
