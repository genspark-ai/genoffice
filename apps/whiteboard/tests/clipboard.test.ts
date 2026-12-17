import { describe, expect, it } from 'vitest'
import { arrivalOffset, copiedText, pastesObjects } from '../src/renderer/clipboard'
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
const pen = { ...shape('p', 0, 0), type: 'pen', points: [] } as unknown as Shape

describe('what a paste means', () => {
  const copied = [shape('a', 0, 0), pen, shape('b', 200, 0)]

  it('puts the words of the copied objects on the system clipboard, one line each', () => {
    expect(copiedText(copied)).toBe('a\np\nb')
  })

  it('is the objects while the system clipboard still holds their words, or nothing', () => {
    expect(pastesObjects('a\np\nb', copied)).toBe(true)
    expect(pastesObjects('', copied)).toBe(true)
    expect(pastesObjects(undefined, copied)).toBe(true)
  })

  it('is the text once something else was copied, or when no objects are', () => {
    expect(pastesObjects('copied in another app', copied)).toBe(false)
    expect(pastesObjects('', [])).toBe(false)
  })
})

describe('where objects from another board land', () => {
  const items = [shape('a', 1000, 1000), shape('b', 1200, 1000)]

  it('centres them on the point', () => {
    expect(arrivalOffset([], items, { x: 0, y: 0 })).toEqual({ x: -1150, y: -1030 })
  })

  it('steps aside from each earlier paste at the same point', () => {
    const at = { x: 0, y: 0 }
    const land = (offset: { x: number; y: number }) =>
      items.map((item, index) =>
        shape(`n${index}${offset.x}`, item.x + offset.x, item.y + offset.y),
      )
    const first = arrivalOffset([], items, at)!
    const second = arrivalOffset(land(first), items, at)!
    expect(second).toEqual({ x: first.x + 24, y: first.y + 24 })
    expect(arrivalOffset([...land(first), ...land(second)], items, at)).toEqual({
      x: first.x + 48,
      y: first.y + 48,
    })
  })

  it('does not step aside for an object of another size lying there', () => {
    const there = shape('wide', -150, -30, { width: 300 })
    expect(arrivalOffset([there], items, { x: 0, y: 0 })).toEqual({ x: -1150, y: -1030 })
  })

  it('leaves a pool to its own spacing', () => {
    const pool = [shape('pool', 0, 0, { type: 'pool' }), shape('lane', 0, 40, { type: 'lane' })]
    expect(arrivalOffset([], pool, { x: 500, y: 500 })).toBeUndefined()
  })
})
