import { tabFolderLabels, tabNameWithFolder } from '../shared/tab-names'
import type { TabSummary } from '../shared/tabs-api'

/**
 * The "all tabs" list behind the button at the strip's end.
 *
 * When the strip has collapsed tabs into this list, they are what the list was
 * opened for: they come first, as a group of their own, and the tabs still on
 * the strip follow below a separator. Both groups keep the strip's order.
 * Every name is given whole, and same-named files carry their folder.
 */
export interface TabListEntry {
  id: string
  kind: TabSummary['kind']
  label: string
  /** the current tab */
  checked: boolean
}

export interface TabListGroups {
  /** the tabs collapsed into the list — empty while every tab is on the strip */
  collapsed: TabListEntry[]
  /** the tabs on the strip, Home first */
  shown: TabListEntry[]
}

/** How many ids the strip may name as collapsed: more than that is not a tab strip. */
const COLLAPSED_MAX = 2000

/** The collapsed ids as the strip sent them; anything else counts as none. */
export function parseCollapsedIds(payload: unknown): string[] {
  if (!Array.isArray(payload) || payload.length > COLLAPSED_MAX) return []
  return payload.filter((id): id is string => typeof id === 'string' && id.length > 0)
}

/**
 * @param tabs         every tab in strip order, Home first
 * @param collapsedIds the tabs the strip does not show (an id that is no tab's is ignored)
 */
export function tabListGroups(
  tabs: readonly TabSummary[],
  collapsedIds: readonly string[],
): TabListGroups {
  const folders = tabFolderLabels(tabs)
  const collapsed = new Set(collapsedIds)
  const groups: TabListGroups = { collapsed: [], shown: [] }
  for (const tab of tabs) {
    const entry: TabListEntry = {
      id: tab.id,
      kind: tab.kind,
      label: tabNameWithFolder(tab.title, folders.get(tab.id)),
      checked: tab.active,
    }
    // Home is never collapsed, whatever the strip says
    if (collapsed.has(tab.id) && tab.kind !== 'home') groups.collapsed.push(entry)
    else groups.shown.push(entry)
  }
  return groups
}
