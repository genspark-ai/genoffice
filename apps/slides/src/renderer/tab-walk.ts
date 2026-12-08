import type { RenderNode } from '@genoffice/pptx-render'

export interface TabStop {
  id: string
  /** the top-level group this stop is a member of, at any depth */
  groupId?: string
}

/**
 * The order Tab walks the objects of a slide, as PowerPoint does: back to front, and a
 * group is followed by its members before the walk goes on to the next object, a group
 * among them by its own. So Tab on a selected group goes into it, Tab on its last member
 * leaves for the next object, and Shift+Tab on its first member selects the group.
 */
export function tabStops(nodes: readonly RenderNode[]): TabStop[] {
  return nodes
    .filter((n) => !n.decoration && !n.background && n.type !== 'placeholder-chip')
    .flatMap((n): TabStop[] => [
      { id: n.sourceId },
      // a diagram is one object: the shapes drawn for it are not members to walk
      ...members(n, n.sourceId),
    ])
}

const members = (n: RenderNode, groupId: string): TabStop[] =>
  n.type === 'group' && !n.smartArt
    ? n.children.flatMap((c) => [{ id: c.sourceId, groupId }, ...members(c, groupId)])
    : []

/** The stop after (or before) the selected one, wrapping; from nothing, the first (or last) */
export function nextTabStop(
  stops: readonly TabStop[],
  current: TabStop | null,
  dir: 1 | -1,
): TabStop | null {
  if (!stops.length) return null
  const at = current
    ? stops.findIndex(
        (s) => s.id === current.id && (s.groupId ?? null) === (current.groupId ?? null),
      )
    : -1
  if (at < 0) return stops[dir > 0 ? 0 : stops.length - 1]!
  return stops[(at + dir + stops.length) % stops.length]!
}
