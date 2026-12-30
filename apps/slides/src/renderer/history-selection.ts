import type { RenderSlide } from '@genoffice/pptx-render'

/**
 * Source ids on the post-undo/redo slide that correspond to a previous selection.
 * Reparsing after a history step can reassign sourceId, so callers pass both the
 * old sourceIds and their durableIds; a selected object that no longer exists is
 * simply dropped (genoffice#3520 item 3).
 */
export function restoreHistorySelection(
  slide: RenderSlide | undefined,
  keep: readonly string[],
): string[] {
  if (!slide || keep.length === 0) return []
  return slide.nodes
    .filter((n) => keep.includes(n.sourceId) || (n.durableId ? keep.includes(n.durableId) : false))
    .map((n) => n.sourceId)
}
