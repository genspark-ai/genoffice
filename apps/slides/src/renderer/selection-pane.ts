import type { SlideObjectChildRow, SlideObjectRow } from '../shared/ipc'

/** Rows the pane's Hide All / Show All acts on: Hide All while anything shows, Show All once nothing does */
export function hideAllTargets(rows: readonly SlideObjectRow[]): {
  hidden: boolean
  sourceIds: string[]
} {
  const shown = rows.filter((row) => !row.hidden)
  const hidden = shown.length > 0
  return { hidden, sourceIds: (hidden ? shown : rows).map((row) => row.sourceId) }
}

/** The selection after a click on a row: a plain click picks it, Shift or the command key adds or removes it */
export function selectionAfterRowClick(
  row: SlideObjectRow,
  selected: readonly string[],
  adding: boolean,
): string[] {
  // a hidden object has nothing on the slide to select
  if (row.hidden) return [...selected]
  if (!adding) return [row.sourceId]
  return selected.includes(row.sourceId)
    ? selected.filter((id) => id !== row.sourceId)
    : [...selected, row.sourceId]
}

/** The name a rename commits, or null when it would change nothing */
export function committedName(row: { name: string }, draft: string): string | null {
  const name = draft.trim()
  return name && name !== row.name ? name : null
}

/** Rows Lock All / Unlock All acts on: Lock All while anything is free, Unlock All once nothing is */
export function lockAllTargets(rows: readonly SlideObjectRow[]): {
  locked: boolean
  sourceIds: string[]
} {
  const free = rows.filter((row) => !row.locked)
  const locked = free.length > 0
  return { locked, sourceIds: (locked ? free : rows).map((row) => row.sourceId) }
}

/** One line of the pane: a top-level object, or a member of an expanded group */
export interface PaneLine {
  sourceId: string
  /** names the line across edits that renew `sourceId`: what an expanded group is remembered by */
  key: string
  name: string
  kind: string
  depth: number
  /** the top-level object the line belongs to; the line itself when depth is 0 */
  top: SlideObjectRow
  /** the group directly above a member; undefined for a top-level object */
  parentId?: string
  /** for a member: the direct member of the top-level group it is or sits in, the one the slide can select */
  memberId?: string
  /** for a member: what names it to the main process */
  nvId?: string
  /** the line's own state: a member is hidden and locked apart from its group */
  hidden: boolean
  locked: boolean
  expandable: boolean
}

/** The lines to show: every top-level object, and the members of the groups whose `key` is in `expanded` */
export function paneLines(
  rows: readonly SlideObjectRow[],
  expanded: ReadonlySet<string>,
): PaneLine[] {
  const out: PaneLine[] = []
  const members = (
    children: readonly SlideObjectChildRow[],
    top: SlideObjectRow,
    parentId: string,
    parentKey: string,
    depth: number,
    within?: string,
  ) => {
    for (const child of children) {
      const memberId = within ?? child.sourceId
      const key = `${parentKey}/${child.nvId}`
      out.push({
        memberId,
        sourceId: child.sourceId,
        key,
        nvId: child.nvId,
        name: child.name,
        kind: child.kind,
        hidden: child.hidden,
        locked: child.locked,
        depth,
        top,
        parentId,
        expandable: !!child.children?.length,
      })
      if (child.children && expanded.has(key)) {
        members(child.children, top, child.sourceId, key, depth + 1, memberId)
      }
    }
  }
  for (const row of rows) {
    const key = row.key ?? row.sourceId
    out.push({
      sourceId: row.sourceId,
      key,
      name: row.name,
      kind: row.kind,
      hidden: row.hidden,
      locked: row.locked,
      depth: 0,
      top: row,
      expandable: !!row.children?.length,
    })
    if (row.children && expanded.has(key)) members(row.children, row, row.sourceId, key, 1)
  }
  return out
}

/**
 * Where a dragged row lands in the stacking order of `rows` (0 = back): the slide's
 * top-level objects, or the members of one group. The pane lists frontmost first, so
 * `before` is the row it was dropped above, or null for the end of the list. Null when
 * the drop changes nothing.
 */
export function dropStackIndex(
  rows: ReadonlyArray<{ sourceId: string }>,
  dragged: string,
  before: string | null,
): number | null {
  const from = rows.findIndex((row) => row.sourceId === dragged)
  if (from < 0 || before === dragged) return null
  const rest = rows.filter((row) => row.sourceId !== dragged)
  const at = before === null ? rest.length : rest.findIndex((row) => row.sourceId === before)
  if (at < 0 || at === from) return null
  return rest.length - at
}

/** The members of the group with this id, frontmost first; the group may sit inside another. */
export function membersOf(
  rows: readonly SlideObjectRow[],
  groupId: string,
): readonly SlideObjectChildRow[] {
  const find = (
    list: ReadonlyArray<SlideObjectRow | SlideObjectChildRow>,
  ): readonly SlideObjectChildRow[] | null => {
    for (const row of list) {
      if (row.sourceId === groupId) return row.children ?? []
      const below = row.children && find(row.children)
      if (below) return below
    }
    return null
  }
  return find(rows) ?? []
}
