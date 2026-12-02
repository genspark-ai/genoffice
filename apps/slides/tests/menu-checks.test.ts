import { describe, expect, it } from 'vitest'
import {
  applyMenuChecks,
  applyMenuEnabled,
  isMenuItemDisabled,
  clickedByAccelerator,
  menuItemId,
  restoreMenuCheck,
} from '../src/main/menu-checks'
import type { CommandId } from '../src/shared/commands'

const TOGGLES: CommandId[] = ['view-normal', 'view-sorter', 'toggle-ruler', 'hide-slide']

function fakeMenu(checked: CommandId[]) {
  const items = new Map(TOGGLES.map((id) => [menuItemId(id), { checked: checked.includes(id) }]))
  return {
    getMenuItemById: (id: string) => items.get(id) ?? null,
    checked: () => TOGGLES.filter((id) => items.get(menuItemId(id))!.checked),
  }
}

describe('slides menu check marks', () => {
  it('shows the state the tab reported, whatever the items showed before', () => {
    const menu = fakeMenu(['view-normal', 'toggle-ruler'])
    applyMenuChecks(menu, TOGGLES, { checked: ['view-sorter', 'hide-slide'] })
    expect(menu.checked()).toEqual(['view-sorter', 'hide-slide'])
  })

  it('clears every check for a tab that has not reported yet', () => {
    const menu = fakeMenu(['view-normal', 'toggle-ruler'])
    applyMenuChecks(menu, TOGGLES, undefined)
    expect(menu.checked()).toEqual([])
  })

  it('skips a toggle the built menu does not hold', () => {
    const menu = fakeMenu([])
    expect(() =>
      applyMenuChecks(menu, [...TOGGLES, 'toggle-guides'], { checked: ['toggle-guides'] }),
    ).not.toThrow()
  })

  it('undoes the flip a click gives a checkbox item', () => {
    const state = { checked: ['view-normal'] as CommandId[] }
    // the view already shown: the click unchecked it, and no report will follow
    const shown = { checked: false }
    restoreMenuCheck(shown, 'view-normal', state)
    expect(shown.checked).toBe(true)
    // a toggle the renderer ignores (slide show, reading view, crop, master view)
    const ignored = { checked: true }
    restoreMenuCheck(ignored, 'toggle-ruler', state)
    expect(ignored.checked).toBe(false)
    const unreported = { checked: true }
    restoreMenuCheck(unreported, 'hide-slide', undefined)
    expect(unreported.checked).toBe(false)
  })

  it('reads where a click came from, and takes a click without an event as unknown', () => {
    expect(clickedByAccelerator({ triggeredByAccelerator: true })).toBe(true)
    expect(clickedByAccelerator({ triggeredByAccelerator: false })).toBe(false)
    expect(clickedByAccelerator({})).toBeUndefined()
    expect(clickedByAccelerator(undefined)).toBeUndefined()
  })

  it('greys out the items the tab reported, a whole command or one pick of it', () => {
    const state = { checked: [], disabled: ['crop', 'align-objects:distribute-h'] }
    expect(isMenuItemDisabled(state, 'crop')).toBe(true)
    expect(isMenuItemDisabled(state, 'align-objects', 'left')).toBe(false)
    expect(isMenuItemDisabled(state, 'align-objects', 'distribute-h')).toBe(true)
    expect(isMenuItemDisabled(undefined, 'crop')).toBe(false)

    const item = (id: string | undefined, sub?: object[]) => ({
      id,
      enabled: true,
      submenu: sub ? { items: sub } : null,
    })
    const left = item(menuItemId('align-objects', 'left'))
    const distribute = item(menuItemId('align-objects', 'distribute-h'))
    const crop = item(menuItemId('crop'))
    const host = item('window-menu')
    applyMenuEnabled([item(undefined, [left, distribute]), crop, host] as never, state)
    expect([left.enabled, distribute.enabled, crop.enabled, host.enabled]).toEqual([
      true,
      false,
      false,
      true,
    ])
    applyMenuEnabled([crop] as never, { checked: [] })
    expect(crop.enabled).toBe(true)
  })

  it('greys out a submenu inside a menu when nothing in it can be picked, never a menu of the bar', () => {
    const state = { checked: [], disabled: ['rotate-left', 'rotate-right'] }
    const leaf = (id: string) => ({ id: menuItemId(id as CommandId), enabled: true })
    const sub = (items: object[]) => ({ enabled: true, submenu: { items } })
    const rotate = sub([
      leaf('rotate-left'),
      { type: 'separator', enabled: true },
      leaf('rotate-right'),
    ])
    const align = sub([leaf('group'), leaf('rotate-left')])
    const recent = sub([{ id: 'recent-1', enabled: false }])
    const arrange = sub([rotate, align, recent])
    const empty = sub([leaf('rotate-left')])
    applyMenuEnabled([arrange, empty] as never, state)
    expect([rotate.enabled, align.enabled, recent.enabled]).toEqual([false, true, true])
    expect([arrange.enabled, empty.enabled]).toEqual([true, true])

    applyMenuEnabled([arrange] as never, { checked: [], disabled: [] })
    expect(rotate.enabled).toBe(true)
  })
})
