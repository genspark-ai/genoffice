import { describe, expect, it } from 'vitest'
import { pinched, worldPoint } from '../src/renderer/geometry'

const at = (x: number, y: number) => ({ x, y })

describe('two fingers on the board', () => {
  const camera = { x: 40, y: -20, zoom: 1.5 }

  it('zoom by how far apart they go, about the spot between them', () => {
    const from: [ReturnType<typeof at>, ReturnType<typeof at>] = [at(200, 300), at(400, 300)]
    const view = pinched(camera, from, [at(100, 300), at(500, 300)])
    expect(view.zoom).toBeCloseTo(3)
    expect(worldPoint(at(300, 300), view)).toEqual(worldPoint(at(300, 300), camera))
  })

  it('carry the board along when they move together', () => {
    const view = pinched(camera, [at(200, 300), at(400, 300)], [at(260, 350), at(460, 350)])
    expect(view).toEqual({ x: 100, y: 30, zoom: 1.5 })
  })

  it('stop at the ends of the zoom, still about the spot between them', () => {
    const from: [ReturnType<typeof at>, ReturnType<typeof at>] = [at(290, 300), at(310, 300)]
    const near = pinched(camera, from, [at(0, 300), at(600, 300)])
    expect(near.zoom).toBe(4)
    expect(worldPoint(at(300, 300), near)).toEqual(worldPoint(at(300, 300), camera))
    expect(pinched(camera, [at(0, 300), at(600, 300)], from).zoom).toBe(0.1)
  })
})
