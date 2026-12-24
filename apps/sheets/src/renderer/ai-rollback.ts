import { carriedUndoItem, type UndoRedoStacks } from './undo-carry'

/**
 * Where a run's edits begin in the workbook's history: the first undo entry the run pushed.
 * The entry is held by identity, so the point survives the stack dropping its oldest entries
 * and follows the entry across a save. The in-memory workbook keeps revisions instead, and
 * its point counts the ones the run made.
 */
export type SheetsRollbackPoint = { readonly first: object } | { readonly adapterSteps: number }

export interface SheetsRollbackEntry {
  readonly snapshot?: SheetsRollbackPoint | undefined
  readonly rolledBack?: boolean | undefined
  readonly rollbackUndo?: boolean | undefined
}

/** The entry as the stacks hold it now (a save replaces entries with carried copies), or null once it left both. */
export function liveUndoItem(item: object, stacks: UndoRedoStacks): object | null {
  let current: object | undefined = item
  while (current) {
    if (stacks.undo.includes(current) || stacks.redo.includes(current)) return current
    current = carriedUndoItem(current)
  }
  return null
}

/** What rolling back to `first` undoes: that entry and every newer one. */
export function undoItemsFrom(first: object, stacks: UndoRedoStacks): readonly object[] {
  const live = liveUndoItem(first, stacks)
  const at = live ? stacks.undo.indexOf(live) : -1
  return at < 0 ? [] : stacks.undo.slice(at)
}

export type RollbackStanding =
  | { readonly state: 'reverted'; readonly items: readonly object[] }
  | { readonly state: 'reapplied' | 'gone' }

/**
 * Where a roll-back stands: every entry it undid is on the undo stack again (redone), all of
 * them can still be redone, or the history moved on and at least one is gone.
 */
export function rollbackStanding(
  undone: readonly object[],
  stacks: UndoRedoStacks,
): RollbackStanding {
  const items: object[] = []
  for (const item of undone) {
    const live = liveUndoItem(item, stacks)
    if (!live) return { state: 'gone' }
    items.push(live)
  }
  if (items.every((item) => stacks.undo.includes(item))) return { state: 'reapplied' }
  return { state: 'reverted', items }
}

/**
 * Release every stack-held point: the history below can no longer be walked back. A reply
 * that was rolled back keeps its point until the stacks settle it, so its footer ends on the
 * rolled-back note and not on an action.
 */
export function dropStackPoints<T extends SheetsRollbackEntry>(
  entries: readonly T[],
): readonly T[] {
  const held = (entry: T): boolean =>
    !!entry.snapshot && 'first' in entry.snapshot && !entry.rolledBack
  return entries.some(held)
    ? entries.map((entry) => (held(entry) ? { ...entry, snapshot: undefined } : entry))
    : entries
}

/** Release the points whose entry left the undo stack; returns the input when none did. */
export function dropLostPoints<T extends SheetsRollbackEntry>(
  entries: readonly T[],
  stacks: UndoRedoStacks,
): readonly T[] {
  let out: T[] | null = null
  entries.forEach((entry, index) => {
    const point = entry.snapshot
    if (!point || !('first' in point) || entry.rolledBack) return
    const live = liveUndoItem(point.first, stacks)
    if (live === point.first && stacks.undo.includes(live)) return
    out ??= [...entries]
    out[index] = {
      ...entry,
      snapshot: live && stacks.undo.includes(live) ? { first: live } : undefined,
    }
  })
  return out ?? entries
}
