import { applyBoardOps } from '../ops'
import { pageOf, type Board } from '../shared/board'
import type { ExternalOpsOutcome, ExternalOpsRequest } from '../shared/external-ops'

/** What a list of operations from outside the editor does to the board, starting on the page `on`. */
export function runExternalOps(
  board: Board,
  on: string,
  ops: readonly unknown[],
  atomic: boolean,
  id: () => string,
): ExternalOpsOutcome {
  const result = applyBoardOps(board, on, ops, { id })
  // a list that only moves to another page changes nothing, and still lands
  if ((atomic && result.rejected.length) || !result.applied.length) {
    return { applied: [], rejected: result.rejected, page: on, touched: [] }
  }
  const live = new Set(pageOf(result.board, result.page).shapes.map((shape) => shape.id))
  const touched = new Set(result.applied.flatMap((item) => item.ids))
  return {
    ...(result.board === board ? {} : { board: result.board }),
    page: result.page,
    applied: result.applied,
    rejected: result.rejected,
    touched: [...touched].filter((item) => live.has(item)),
  }
}

/** A request that reached the editor after its sender stopped waiting: applying it would change the board behind a reported failure. */
export function isExpired(request: Pick<ExternalOpsRequest, 'expires'>, now: number): boolean {
  return !Number.isFinite(request.expires) || now > request.expires
}
