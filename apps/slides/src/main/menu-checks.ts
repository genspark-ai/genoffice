import type { CommandId, CommandMenuState } from '../shared/commands'

const PREFIX = 'slides:'

export const menuItemId = (id: CommandId, payload?: string): string =>
  `${PREFIX}${id}${payload === undefined ? '' : `:${payload}`}`

export const isMenuItemDisabled = (
  state: CommandMenuState | undefined,
  id: CommandId,
  payload?: string,
): boolean =>
  !!state?.disabled &&
  (state.disabled.includes(id) ||
    (payload !== undefined && state.disabled.includes(`${id}:${payload}`)))

interface EnableItem {
  id?: string
  type?: string
  enabled: boolean
  submenu?: { items: EnableItem[] } | null
}

const isOwn = (item: EnableItem): boolean =>
  item.type === 'separator' || !!item.submenu || !!item.id?.startsWith(PREFIX)

/**
 * Greys out the built command items the renderer reported as doing nothing now,
 * and a submenu inside a menu when nothing in it can be picked. The menus of the
 * bar itself stay enabled, as on macOS.
 */
export function applyMenuEnabled(
  items: EnableItem[],
  state: CommandMenuState | undefined,
  inMenu = false,
): void {
  for (const item of items) {
    if (item.id?.startsWith(PREFIX)) {
      const [id, payload] = item.id.slice(PREFIX.length).split(/:(.*)/s)
      item.enabled = !isMenuItemDisabled(state, id as CommandId, payload)
    }
    if (!item.submenu) continue
    const children = item.submenu.items
    applyMenuEnabled(children, state, true)
    if (inMenu && children.every(isOwn))
      item.enabled = children.some((child) => child.type !== 'separator' && child.enabled)
  }
}

interface CheckItem {
  checked: boolean
}

/** Makes the built toggle items show what the renderer last reported */
export function applyMenuChecks(
  menu: { getMenuItemById: (id: string) => CheckItem | null },
  toggles: readonly CommandId[],
  state: CommandMenuState | undefined,
): void {
  for (const id of toggles) {
    const item = menu.getMenuItemById(menuItemId(id))
    if (item) item.checked = !!state?.checked.includes(id)
  }
}

/**
 * Electron flips a checkbox item before its click runs. The renderer may
 * ignore the command or leave the state as it was (the view already shown),
 * and then never reports: put the check back to the reported state, which the
 * next report replaces if the command did change it.
 */
export function restoreMenuCheck(
  item: CheckItem,
  id: CommandId,
  state: CommandMenuState | undefined,
): void {
  item.checked = !!state?.checked.includes(id)
}

/** A click made from code (tests, the shell) carries no event: the source is then unknown */
export function clickedByAccelerator(
  event: { triggeredByAccelerator?: boolean } | undefined,
): boolean | undefined {
  const viaKey = event?.triggeredByAccelerator
  return typeof viaKey === 'boolean' ? viaKey : undefined
}
