import { describe, expect, it } from 'vitest'
import { blankBoard } from '../src/shared/board'
import { buildBoardRequest } from '../src/renderer/ai/board-assistant'
import { fitShows, fitTo, reveal, viewBox } from '../src/renderer/geometry'

const WIDTH = 1000
const HEIGHT = 700

describe('what the assistant changes stays on screen', () => {
  it('tells the assistant which part of the board is on screen', () => {
    const view = viewBox({ x: -300, y: 120, zoom: 1.5 }, WIDTH, HEIGHT)
    const { user } = buildBoardRequest(blankBoard('Plan'), new Set(), 'board', 'Move it', [], view)
    expect(JSON.parse(user).board.view).toEqual({ x: 253, y: -43, width: 560, height: 393 })
    expect(
      JSON.parse(buildBoardRequest(blankBoard('Plan'), new Set(), 'none', 'Hi', [], view).user),
    ).not.toHaveProperty('board')
  })

  it('leaves the view alone for an object placed inside it', () => {
    const camera = fitTo({ x: 400, y: 300, width: 480, height: 360 }, WIDTH, HEIGHT)
    const view = viewBox(camera, WIDTH, HEIGHT)
    const corner = { x: view.x + view.width - 360, y: view.y, width: 360, height: 270 }
    expect(reveal(camera, corner, WIDTH, HEIGHT)).toBe(camera)
  })

  it('follows a picture moved off screen, at the same zoom', () => {
    const camera = fitTo({ x: 400, y: 300, width: 480, height: 360 }, WIDTH, HEIGHT)
    const moved = { x: 1200, y: 40, width: 360, height: 269 }
    const next = reveal(camera, moved, WIDTH, HEIGHT)
    expect(next.zoom).toBe(camera.zoom)
    const view = viewBox(next, WIDTH, HEIGHT)
    expect(moved.x + moved.width).toBeCloseTo(view.x + view.width)
    expect(moved.y).toBeCloseTo(view.y)
  })

  it('knows when a fit would cut a span off at its ends', () => {
    expect(fitShows({ x: 0, y: 0, width: 8000, height: 400 }, WIDTH, HEIGHT)).toBe(true)
    expect(fitShows({ x: 0, y: 0, width: 9000, height: 400 }, WIDTH, HEIGHT)).toBe(false)
  })

  it('fits what is larger than the screen', () => {
    const wide = { x: -2000, y: 0, width: 6000, height: 400 }
    expect(reveal({ x: 0, y: 0, zoom: 1 }, wide, WIDTH, HEIGHT)).toEqual(fitTo(wide, WIDTH, HEIGHT))
  })
})
