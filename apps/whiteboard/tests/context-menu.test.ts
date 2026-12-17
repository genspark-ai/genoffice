import { describe, expect, it } from 'vitest'
import {
  menuPlace,
  menuSelection,
  pasteOffset,
  pressHeld,
  rowChosen,
} from '../src/renderer/context-menu'
import type { Shape } from '../src/shared/board'

const shape = (id: string, x: number, y: number, extra: object = {}): Shape =>
  ({
    id,
    type: 'rectangle',
    x,
    y,
    width: 100,
    height: 60,
    color: '#ffffff',
    text: id,
    ...extra,
  }) as Shape

describe('what a right-click selects', () => {
  const shapes = [
    shape('a', 0, 0),
    shape('b', 200, 0, { group: 'g' }),
    shape('c', 400, 0, { group: 'g' }),
  ]

  it('keeps a selection the click lands in', () => {
    const selection = new Set(['a', 'b', 'c'])
    expect(menuSelection(shapes, selection, 'a')).toBe(selection)
  })

  it('moves to the object under the pointer, with its whole group', () => {
    expect([...menuSelection(shapes, new Set(['a']), 'b')].sort()).toEqual(['b', 'c'])
    expect([...menuSelection(shapes, new Set(), 'a')]).toEqual(['a'])
  })

  it('clears on empty canvas, but not on a handle of the selection', () => {
    const selection = new Set(['a'])
    expect(menuSelection(shapes, selection).size).toBe(0)
    expect(menuSelection(shapes, selection, undefined, true)).toBe(selection)
  })
  it('treats an object that is no longer on the board as empty canvas', () => {
    expect(menuSelection(shapes, new Set(['gone']), 'gone').size).toBe(0)
  })
})

describe('where the menu opens', () => {
  const menu = { width: 220, height: 300 }
  const room = { width: 1000, height: 700 }

  it('opens at the pointer when it fits', () => {
    expect(menuPlace({ x: 300, y: 200 }, menu, room)).toEqual({ x: 300, y: 200 })
  })

  it('is pulled back inside the right and bottom edges', () => {
    expect(menuPlace({ x: 990, y: 690 }, menu, room)).toEqual({ x: 772, y: 392 })
  })

  it('stays on screen in a workspace smaller than the menu', () => {
    expect(menuPlace({ x: 50, y: 50 }, menu, { width: 200, height: 200 })).toEqual({ x: 8, y: 8 })
  })
})

describe('where a paste from the menu lands', () => {
  it('centres the copied objects on the pointer', () => {
    const items = [shape('a', 100, 100), shape('b', 300, 100)]
    expect(pasteOffset(items, { x: 1000, y: 500 })).toEqual({ x: 750, y: 370 })
  })

  it('leaves a pool to its own spacing', () => {
    const lane = shape('l', 0, 0, { type: 'lane', group: 'p' })
    expect(pasteOffset([lane, shape('a', 10, 10)], { x: 500, y: 500 })).toBeUndefined()
    expect(pasteOffset([], { x: 500, y: 500 })).toBeUndefined()
  })
})

describe('a press that asks for the menu', () => {
  it('is one that has stayed put, not a drag under way', () => {
    expect(pressHeld({ x: 100, y: 100 }, { x: 103, y: 102 })).toBe(true)
    expect(pressHeld({ x: 100, y: 100 }, { x: 100, y: 110 })).toBe(false)
  })
})

describe('a click on a menu row', () => {
  it('runs the row when the press began on the menu or came from the keyboard', () => {
    expect(rowChosen(1, true)).toBe(true)
    expect(rowChosen(0, false)).toBe(true)
  })

  it('is ignored when it is the lift of the press that opened the menu', () => {
    expect(rowChosen(1, false)).toBe(false)
  })
})
