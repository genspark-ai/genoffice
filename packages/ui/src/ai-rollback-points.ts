/**
 * Roll-back points kept on an AI panel's chat entries, for the editors whose document is
 * text (Markdown, HTML).
 *
 * A run that edits the document pins the text it started from onto its reply, and the reply's
 * roll-back action renders from that field. Each point is a whole copy of the document, so
 * only the newest few are kept: an entry whose point is released keeps its text and loses the
 * action, and no button can point at a copy that is gone.
 *
 * Rolling back does not throw the points away at once: the reply offers to put the edits back
 * in the action's place, until the document is changed again. After that, and on the later
 * runs taken back with it, the place only says the run was rolled back.
 */

/** Runs whose roll-back point is kept. */
export const MAX_ROLLBACK_POINTS = 20
/** Memory the kept points may take together (UTF-16, two bytes a character). */
export const MAX_ROLLBACK_BYTES = 25 * 1024 * 1024
/** Newest points kept whatever their size, so a very large document can still be rolled back. */
export const MIN_ROLLBACK_POINTS = 3

/**
 * Release every roll-back point past the newest {@link MAX_ROLLBACK_POINTS}, or past the
 * byte budget once {@link MIN_ROLLBACK_POINTS} are kept. `chars` measures one point.
 *
 * Returns the input array itself when nothing was released.
 */
export function boundRollbackPoints<S, T extends { snapshot?: S }>(
  entries: readonly T[],
  chars: (snapshot: S) => number,
): T[] {
  let kept = 0
  let bytes = 0
  let over = false
  let out: T[] | null = null
  // newest first: once one point is over the budget, every older one goes with it
  for (let i = entries.length - 1; i >= 0; i--) {
    const entry = entries[i]!
    if (entry.snapshot === undefined) continue
    if (!over) {
      kept++
      bytes += chars(entry.snapshot) * 2
      over =
        kept > MAX_ROLLBACK_POINTS || (bytes > MAX_ROLLBACK_BYTES && kept > MIN_ROLLBACK_POINTS)
    }
    if (over) {
      out ??= [...entries]
      out[i] = { ...entry, snapshot: undefined }
    }
  }
  return out ?? (entries as T[])
}

/** What a chat entry carries for its run's roll-back. */
export interface RollbackEntry<S = unknown> {
  /** the document before the run's first edit */
  snapshot?: S | undefined
  /** the run's edits were rolled back: the reply says so where it has no action to offer */
  rolledBack?: boolean | undefined
  /** the roll-back was started from this reply and can still be undone from it */
  rollbackUndo?: boolean | undefined
}

/** A roll-back that can still be undone: its entries are marked and still hold their point. */
const pending = (entry: RollbackEntry): boolean =>
  !!entry.rolledBack && entry.snapshot !== undefined

/**
 * The document was rolled back to the point on `entries[index]`: that run and every later one
 * are marked rolled back. They keep their points, so undoing the roll-back gives each its
 * action back; an earlier roll-back that was still undoable is settled first.
 */
export function markRolledBack<T extends RollbackEntry>(entries: readonly T[], index: number): T[] {
  return settleRolledBack(entries).map((entry, i) =>
    i >= index && entry.snapshot !== undefined
      ? { ...entry, rolledBack: true, rollbackUndo: i === index }
      : entry,
  )
}

/** The roll-back was undone: the document holds those runs' edits again, and each gets its action back. */
export function unmarkRolledBack<T extends RollbackEntry>(entries: readonly T[]): T[] {
  if (!entries.some(pending)) return entries as T[]
  return entries.map((entry) =>
    pending(entry) ? { ...entry, rolledBack: undefined, rollbackUndo: undefined } : entry,
  )
}

/**
 * The document moved on after a roll-back, so it can no longer be undone from the reply: the
 * rolled-back runs keep their mark and give up their point.
 *
 * Returns the input array itself when no roll-back was waiting.
 */
export function settleRolledBack<T extends RollbackEntry>(entries: readonly T[]): T[] {
  if (!entries.some(pending)) return entries as T[]
  return entries.map((entry) =>
    pending(entry) ? { ...entry, snapshot: undefined, rollbackUndo: undefined } : entry,
  )
}
