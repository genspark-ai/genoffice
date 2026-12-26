type UndoTarget = {
  tagName?: string
  isContentEditable?: boolean
  getAttribute?: (name: string) => string | null
} | null

// a radio or a checkbox keeps focus after a click and has no text history of its own
const CHOICE_INPUTS = new Set(['radio', 'checkbox'])

export function isTextUndoTarget(target: UndoTarget): boolean {
  return (
    !!target &&
    ((target.tagName === 'INPUT' && !CHOICE_INPUTS.has(target.getAttribute?.('type') ?? '')) ||
      target.tagName === 'TEXTAREA' ||
      target.isContentEditable === true)
  )
}

/**
 * The empty AI composer yields undo and redo to the deck after a run. Once the user types again,
 * native input history wins even if they later delete their draft back to an empty string.
 * A number field of the format pane yields them as long as nothing is half-typed in it.
 */
export function shouldRouteHistoryToDeck(target: UndoTarget): boolean {
  return target?.getAttribute?.('data-deck-undo-ready') === 'true'
}
