import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement, type ComponentProps, type ReactElement } from 'react'
import { createRoot } from 'react-dom/client'
import { ColorField } from '../src/renderer/components/ColorField'
import { Ribbon } from '../src/renderer/components/Ribbon'

vi.mock('../src/renderer/ai/AiPanel', () => ({ GensparkMark: () => null }))

beforeEach(() => vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true))
const cleanups: Array<() => void> = []
afterEach(() => {
  cleanups.splice(0).forEach((cleanup) => cleanup())
  vi.unstubAllGlobals()
})

function mount(element: ReactElement) {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  act(() => root.render(element))
  cleanups.push(() => {
    act(() => root.unmount())
    container.remove()
  })
  return container
}

function renderRibbon(over: Partial<ComponentProps<typeof Ribbon>> = {}) {
  const props = {
    disabled: false,
    view: 'preview',
    canvasMode: 'edit',
    canInsert: true,
    canInsertSkeleton: true,
    onInsert: vi.fn(),
    onInsertSkeleton: vi.fn(),
    onAiPreset: vi.fn(),
    onPresent: vi.fn(),
    ...over,
  } as unknown as ComponentProps<typeof Ribbon>
  return mount(createElement(Ribbon, props))
}

/** open the drop-down of the nth wrapper: AI, table, picture, More, Present */
function openMenu(container: HTMLElement, index: number) {
  const wrap = container.querySelectorAll('.rb-menu-wrap')[index]!
  act(() => wrap.querySelector<HTMLButtonElement>('[aria-haspopup]')!.click())
  return wrap
}

describe('ribbon menus', () => {
  it.each([
    ['More', 3, 5],
    ['Present', 4, 3],
  ])('%s is a named menu of glyph rows', (_name, index, count) => {
    const menu = openMenu(renderRibbon(), index).querySelector('.rb-menu')!
    expect(menu.matches('.layout-menu.rb-icon-menu')).toBe(true)
    expect(menu.getAttribute('aria-label')).toBeTruthy()
    const rows = [...menu.querySelectorAll(':scope > [role="menuitem"]')]
    expect(rows).toHaveLength(count)
    expect(rows.every((row) => row.querySelector('svg') && row.querySelector('b'))).toBe(true)
  })

  it('keeps the skeleton row disabled once the page has content', () => {
    const wrap = openMenu(renderRibbon({ canInsertSkeleton: false }), 3)
    const rows = [...wrap.querySelectorAll<HTMLButtonElement>('.rb-menu > button')]
    expect(rows.map((row) => row.disabled)).toEqual([false, false, false, false, true])
  })

  it('flies the theme directions out of a row with a drawn chevron', () => {
    const wrap = openMenu(renderRibbon(), 0)
    const family = wrap.querySelector<HTMLElement>('.rb-menu-family')!
    expect(family.querySelector('svg.rb-menu-arrow')).not.toBeNull()
    expect(family.textContent).not.toContain('\u25b6')
    act(() => family.focus())
    const submenu = family.querySelector('.rb-submenu')!
    expect(submenu.getAttribute('role')).toBe('menu')
    expect(submenu.querySelectorAll('[role="menuitem"]')).toHaveLength(5)
  })

  it('names the table picker and the image address form as dialogs', () => {
    const container = renderRibbon()
    expect(openMenu(container, 1).querySelector('.table-picker')?.getAttribute('role')).toBe(
      'dialog',
    )
    const form = openMenu(container, 2).querySelector('.rb-url-form')!
    expect(form.getAttribute('role')).toBe('dialog')
    expect(form.getAttribute('aria-label')).toBeTruthy()
  })
})

describe('colour popover', () => {
  it('is a dialog named after its field', () => {
    const container = mount(
      createElement(ColorField, { label: 'Fill', value: '#ff0000', onPick: vi.fn() }),
    )
    act(() => container.querySelector<HTMLButtonElement>('.gs-dd-btn')!.click())
    const pop = document.querySelector('.hx-color-pop')!
    expect(pop.getAttribute('role')).toBe('dialog')
    expect(pop.getAttribute('aria-label')).toBe('Fill')
  })
})
