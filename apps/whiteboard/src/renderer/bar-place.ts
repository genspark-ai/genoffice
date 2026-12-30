interface Size {
  width: number
  height: number
}
interface Edges {
  left: number
  top: number
  right: number
  bottom: number
}

// clear of the tool rail on the left, and of the board's other edges
const RAIL = 60
const EDGE = 8
const GAP = 6

/**
 * Where the selection bar goes, in workspace pixels: under the selection, on its left edge,
 * kept inside the board and clear of the tool rail. A selection too low for the bar to
 * fit under it gets the bar above, past its rotate handle; one that fills the height keeps
 * the bar at the bottom.
 */
export function barPlace(selection: Omit<Edges, 'right'>, bar: Size, board: Size) {
  const maxLeft = board.width - EDGE - bar.width
  const maxTop = board.height - EDGE - bar.height
  const under = selection.bottom + 14
  const over = selection.top - 36 - bar.height
  return {
    left: Math.max(RAIL, Math.min(maxLeft, selection.left)),
    top: under <= maxTop ? Math.max(EDGE, under) : over >= EDGE ? Math.min(over, maxTop) : maxTop,
  }
}

/**
 * Where a panel opened from the selection bar goes: on the bar's far side from the selection,
 * beside the two where it is too tall for that, and over them only when nothing else is left.
 */
export function panelPlace(
  selection: Edges,
  bar: { left: number; top: number } & Size,
  panel: Size,
  board: Size,
) {
  const maxTop = Math.max(EDGE, board.height - EDGE - panel.height)
  const left = Math.max(RAIL, Math.min(board.width - EDGE - panel.width, bar.left))
  const under = bar.top + bar.height + GAP
  const over = bar.top - GAP - panel.height
  const above = bar.top < selection.top
  if (above ? over >= EDGE : under <= maxTop) return { left, top: above ? over : under }
  const top = Math.max(EDGE, Math.min(maxTop, bar.top))
  const after = Math.max(selection.right, bar.left + bar.width) + GAP
  if (after + panel.width <= board.width - EDGE) return { left: Math.max(RAIL, after), top }
  const before = Math.min(selection.left, bar.left) - GAP - panel.width
  if (before >= RAIL) return { left: before, top }
  return { left, top: maxTop }
}
