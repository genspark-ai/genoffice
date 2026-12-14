import { applyOps } from '../ops'
import type { Board } from '../shared/board'
import type { ExternalOpsOutcome, ExternalOpsRequest } from '../shared/external-ops'

/** What a list of operations from outside the editor does to the board the user is looking at. */
export function runExternalOps(
  board: Board,
  ops: readonly unknown[],
  atomic: boolean,
  id: () => string,
): ExternalOpsOutcome {
  const result = applyOps(board, ops, { id })
  if ((atomic && result.rejected.length) || result.board === board) {
    return { applied: [], rejected: result.rejected, touched: [] }
  }
  const live = new Set(result.board.shapes.map((shape) => shape.id))
  const touched = new Set(result.applied.flatMap((item) => item.ids))
  return {
    board: result.board,
    applied: result.applied,
    rejected: result.rejected,
    touched: [...touched].filter((item) => live.has(item)),
  }
}

/** A request that reached the editor after its sender stopped waiting: applying it would change the board behind a reported failure. */
export function isExpired(request: Pick<ExternalOpsRequest, 'expires'>, now: number): boolean {
  return !Number.isFinite(request.expires) || now > request.expires
}
