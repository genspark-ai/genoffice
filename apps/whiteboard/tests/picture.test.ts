import { describe, expect, it } from 'vitest'
import { pictureFrame, pictureScope } from '../src/renderer/picture'
import type { Shape } from '../src/shared/board'

const box = (id: string, x: number, y: number, width = 100, height = 60): Shape =>
  ({ id, type: 'rectangle', x, y, width, height, color: '#ffffff', text: id }) as Shape

describe('the frame of a picture', () => {
  it('sits around the objects it is given, with a margin', () => {
    expect(pictureFrame([box('a', 1000, 500, 400, 300)])).toEqual({
      x: 968,
      y: 468,
      width: 464,
      height: 364,
      pixelWidth: 464,
      pixelHeight: 364,
    })
  })

  it('keeps a small selection from becoming a thumbnail, and a huge one inside 4096 pixels', () => {
    expect(pictureFrame([box('a', 0, 0, 10, 10)])).toMatchObject({
      x: -155,
      y: -95,
      width: 320,
      height: 200,
    })
    const wide = pictureFrame([box('a', 0, 0, 10000, 936)])
    expect(wide).toMatchObject({ width: 10064, height: 1000, pixelWidth: 4096, pixelHeight: 407 })
  })
})

describe('what a picture of the selection shows', () => {
  const lane = (id: string, y: number): Shape =>
    ({
      id,
      type: 'lane',
      group: 'p',
      x: 0,
      y,
      width: 600,
      height: 150,
      color: '#ffffff',
      text: id,
    }) as Shape
  const link = (id: string, from: string, to: string): Shape =>
    ({
      id,
      type: 'arrow',
      x: 0,
      y: 0,
      width: 10,
      height: 10,
      color: '#000000',
      points: [
        { x: 0, y: 0 },
        { x: 10, y: 10 },
      ],
      from,
      to,
    }) as Shape

  it('is the selected objects, in the order the board draws them', () => {
    const shapes = [box('a', 0, 0), box('b', 200, 0), box('c', 400, 0)]
    expect(pictureScope(shapes, new Set(['c', 'a'])).map((item) => item.id)).toEqual(['a', 'c'])
  })

  it('leaves out a link whose ends were not selected', () => {
    const shapes = [box('a', 0, 0), box('b', 200, 0), link('ab', 'a', 'b')]
    expect(pictureScope(shapes, new Set(['a'])).map((item) => item.id)).toEqual(['a'])
  })

  it('brings the whole pool of a selected lane, with the links inside it', () => {
    const shapes = [lane('l1', 0), lane('l2', 150), link('across', 'l1', 'l2'), box('out', 900, 0)]
    expect(pictureScope(shapes, new Set(['l1'])).map((item) => item.id)).toEqual([
      'l1',
      'l2',
      'across',
    ])
  })
})
