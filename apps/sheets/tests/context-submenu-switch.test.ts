// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import {
  AIM_GRACE_MS,
  STALE_ATTR,
  headsFor,
  installContextSubmenuSwitch,
} from '../src/renderer/context-submenu-switch'

describe('headsFor', () => {
  const menu = { left: 250, right: 400, top: 100, bottom: 300 }

  it('is true for a move into the triangle toward the near edge', () => {
    expect(headsFor({ x: 100, y: 110 }, { x: 150, y: 130 }, menu)).toBe(true)
  })

  it('is false for a move straight down the menu', () => {
    expect(headsFor({ x: 100, y: 110 }, { x: 102, y: 140 }, menu)).toBe(false)
  })

  it('is false when the pointer has not moved, or is level with the submenu', () => {
    expect(headsFor({ x: 100, y: 110 }, { x: 100, y: 110 }, menu)).toBe(false)
    expect(headsFor({ x: 300, y: 110 }, { x: 310, y: 130 }, menu)).toBe(false)
  })

  it('works for a submenu that opened to the left', () => {
    const left = { left: 0, right: 150, top: 100, bottom: 300 }
    expect(headsFor({ x: 300, y: 110 }, { x: 250, y: 130 }, left)).toBe(true)
  })
})

/// the cell menu as Univer renders it: popup > section > panel > grid > rows
function menu(labels: readonly string[]) {
  const popup = document.createElement('section')
  popup.className = 'univer-popup'
  const section = document.createElement('section')
  const panel = document.createElement('div')
  const grid = document.createElement('div')
  grid.className = 'univer-grid'
  const items = labels.map((label) => {
    const item = document.createElement('div')
    item.className = 'univer-relative'
    const button = document.createElement('button')
    button.textContent = label
    item.append(button)
    grid.append(item)
    return button
  })
  panel.append(grid)
  section.append(panel)
  popup.append(section)
  document.body.append(popup)
  return items
}

function submenu(box: { left: number; right: number; top: number; bottom: number }) {
  const el = document.createElement('div')
  el.setAttribute('data-u-context-menu-submenu', 'true')
  el.getBoundingClientRect = () => ({
    ...box,
    x: box.left,
    y: box.top,
    width: 0,
    height: 0,
    toJSON() {},
  })
  document.body.append(el)
  return el
}

const move = (target: Element, x: number, y: number) =>
  target.dispatchEvent(new MouseEvent('pointermove', { bubbles: true, clientX: x, clientY: y }))

const mounted = () => Promise.resolve()

describe('installContextSubmenuSwitch', () => {
  let dispose = () => {}
  beforeEach(() => {
    vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout', 'performance'] })
    dispose = installContextSubmenuSwitch().dispose
  })
  afterEach(() => {
    dispose()
    vi.useRealTimers()
    document.body.innerHTML = ''
  })

  it('hides the open submenu as soon as another item is entered, and shows it again on its own item', async () => {
    const [insert, remove] = menu(['Insert', 'Delete'])
    move(insert!, 100, 110)
    const inserted = submenu({ left: 250, right: 400, top: 100, bottom: 300 })
    await mounted()
    expect(inserted.hasAttribute(STALE_ATTR)).toBe(false)

    vi.advanceTimersByTime(50)
    move(remove!, 102, 140) // straight down: not toward the submenu
    expect(inserted.hasAttribute(STALE_ATTR)).toBe(true)

    vi.advanceTimersByTime(50)
    move(insert!, 102, 112)
    expect(inserted.hasAttribute(STALE_ATTR)).toBe(false)
  })

  it('keeps the submenu the pointer heads for, and holds back the one it crosses', async () => {
    const [insert, remove] = menu(['Insert', 'Delete'])
    move(insert!, 100, 110)
    const inserted = submenu({ left: 250, right: 400, top: 100, bottom: 300 })
    await mounted()

    vi.advanceTimersByTime(50)
    move(remove!, 150, 130) // diagonal, toward Insert's submenu
    const removed = submenu({ left: 250, right: 400, top: 125, bottom: 325 })
    await mounted()
    expect(inserted.hasAttribute(STALE_ATTR)).toBe(false)
    expect(removed.hasAttribute(STALE_ATTR)).toBe(true)

    // the pointer stops over Delete: Delete's submenu takes over
    vi.advanceTimersByTime(AIM_GRACE_MS)
    expect(inserted.hasAttribute(STALE_ATTR)).toBe(true)
    expect(removed.hasAttribute(STALE_ATTR)).toBe(false)
  })

  it('leaves a submenu alone while the pointer is inside it', async () => {
    const [insert] = menu(['Insert', 'Delete'])
    move(insert!, 100, 110)
    const inserted = submenu({ left: 250, right: 400, top: 100, bottom: 300 })
    await mounted()
    vi.advanceTimersByTime(50)
    move(inserted, 300, 150)
    expect(inserted.hasAttribute(STALE_ATTR)).toBe(false)
  })
})
