import { describe, expect, it } from 'vitest'
import { frameAt, swept } from '../src/renderer/swimlanes'
import { pageShapes } from './one-page'

const box = (id: string, type: string, x: number, y: number, width: number, height: number) => ({
  id,
  type,
  x,
  y,
  width,
  height,
  color: '#ffffff',
  text: '',
})
const area = (x: number, y: number, width: number, height: number) => ({ x, y, width, height })

describe('what a selection drag picks', () => {
  const shapes = pageShapes([
    box('frame', 'frame', 0, 0, 200, 300),
    box('note', 'note', 20, 20, 100, 80),
  ])

  it('takes a frame it goes all the way around, with what lies in it', () => {
    expect(swept(shapes, area(-10, -10, 220, 320))).toEqual(['frame', 'note'])
  })

  it('leaves the frame when dragged inside it, or over part of it', () => {
    expect(swept(shapes, area(10, 10, 50, 50))).toEqual(['note'])
    expect(swept(shapes, area(-10, -10, 100, 100))).toEqual(['note'])
  })

  it('takes a pool only when all of its lanes are inside', () => {
    const pool = pageShapes([
      { ...box('title', 'pool', 0, 0, 400, 30), group: 'p' },
      { ...box('one', 'lane', 0, 30, 400, 100), group: 'p' },
      { ...box('two', 'lane', 0, 130, 400, 100), group: 'p' },
    ])
    expect(swept(pool, area(-10, -10, 420, 250))).toEqual(['title', 'one', 'two'])
    expect(swept(pool, area(-10, -10, 420, 150))).toEqual([])
  })
})

describe('the frame a click on its empty inside means', () => {
  const shapes = pageShapes([
    box('outer', 'frame', 0, 0, 500, 500),
    box('inner', 'frame', 50, 50, 100, 100),
  ])

  it('is the smallest one around the spot', () => {
    expect(frameAt(shapes, { x: 60, y: 60 })?.id).toBe('inner')
    expect(frameAt(shapes, { x: 300, y: 300 })?.id).toBe('outer')
    expect(frameAt(shapes, { x: 900, y: 0 })).toBeUndefined()
  })
})
