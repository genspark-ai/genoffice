/** Order arithmetic for Reorder Objects: layers are listed back to front */

/** `order` with the item at `from` taken out and put back at `to` */
export function moveLayer<T>(order: readonly T[], from: number, to: number): T[] {
  const next = [...order]
  const [item] = next.splice(from, 1)
  if (item === undefined) return next
  next.splice(Math.max(0, Math.min(next.length, to)), 0, item)
  return next
}

/**
 * The slide's whole stacking order after the shown layers were rearranged:
 * the layers trade the places they held among themselves, everything else
 * (hidden objects, objects that do not overlap) stays where it was.
 */
export function mergeLayerOrder(all: readonly string[], layers: readonly string[]): string[] {
  const shown = new Set(layers)
  let next = 0
  return all.map((id) => (shown.has(id) ? layers[next++]! : id))
}

/** the slot a dragged layer lands in, from how far it was dragged along the row */
export function dropIndex(from: number, deltaPx: number, stepPx: number, count: number): number {
  if (!(stepPx > 0)) return from
  return Math.max(0, Math.min(count - 1, from + Math.round(deltaPx / stepPx)))
}
