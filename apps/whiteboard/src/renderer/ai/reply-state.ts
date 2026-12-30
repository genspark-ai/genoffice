import type { Board } from '../../shared/board'

/**
 * Where the board a reply made stands. `latest`: the board is as the reply left it.
 * `kept`: changed since. `undone`: taken back, and the next step to redo or no longer one.
 * `behind`: taken back with steps before it, which are redone first.
 */
export type ReplyState = 'latest' | 'kept' | 'undone' | 'behind'

export function replyStateOf(
  made: Board,
  current: Board,
  undone: { has(board: Board): boolean },
  redo: readonly { board: Board }[],
): ReplyState {
  if (current === made) return 'latest'
  if (!undone.has(made)) return 'kept'
  const at = redo.findIndex((step) => step.board === made)
  return at < 0 || at === redo.length - 1 ? 'undone' : 'behind'
}
