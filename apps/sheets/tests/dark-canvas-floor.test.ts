import { ThemeService } from '@univerjs/core'
import { CanvasColorService } from '@univerjs/engine-render'
import { describe, expect, it } from 'vitest'

import { DARK_CANVAS_FLOOR, invertOntoFloor } from '../src/renderer/dark-canvas-floor'

describe('invertOntoFloor', () => {
  it('lands authored white on the dark floor instead of pure black (#2838)', () => {
    expect(invertOntoFloor([255, 255, 255])).toEqual(DARK_CANVAS_FLOOR)
  })

  it('keeps authored black white', () => {
    expect(invertOntoFloor([0, 0, 0])).toEqual([255, 255, 255])
  })

  it('keeps a hue pointing the same way', () => {
    const [r, g, b] = invertOntoFloor([200, 0, 0])
    expect(r).toBeGreaterThan(g)
    expect(g).toBe(b)
  })
})

describe('Univer CanvasColorService', () => {
  // installDarkCanvasFloor swaps these private members; an upgrade that
  // renames them must fail here, not silently bring the black formula bar back
  it('still has the private _invertAlgo and _cache the floor relies on', () => {
    const service = new CanvasColorService(new ThemeService()) as unknown as Record<string, unknown>
    expect(typeof service._invertAlgo).toBe('function')
    expect(service._cache).toBeInstanceOf(Map)
  })

  it('routes dark-mode colours through a swapped _invertAlgo', () => {
    const theme = new ThemeService()
    theme.setDarkMode(true)
    const service = new CanvasColorService(theme)
    ;(service as unknown as { _invertAlgo: typeof invertOntoFloor })._invertAlgo = (c) =>
      invertOntoFloor(c)
    expect(service.getRenderColor('#ffffff')).toBe('#1e1e1e')
  })
})
