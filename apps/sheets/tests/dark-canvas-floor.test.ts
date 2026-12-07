import { ThemeService, Univer, UniverInstanceType } from '@univerjs/core'
import {
  CanvasColorService,
  ICanvasColorService,
  UniverRenderEnginePlugin,
} from '@univerjs/engine-render'
import { afterEach, describe, expect, it } from 'vitest'

import { CANVAS_COLORS } from '../src/renderer/canvas-colors'
import {
  installDarkCanvasFloor,
  invertOntoFloor,
  rgbOfHex,
} from '../src/renderer/dark-canvas-floor'

const FLOOR = rgbOfHex(CANVAS_COLORS.dark.surfaceFloor)

describe('invertOntoFloor', () => {
  it('lands authored white on the dark surface tone instead of pure black (#2838)', () => {
    expect(invertOntoFloor([255, 255, 255], FLOOR)).toEqual(FLOOR)
  })

  it('keeps authored black white', () => {
    expect(invertOntoFloor([0, 0, 0], FLOOR)).toEqual([255, 255, 255])
  })

  it('keeps a hue pointing the same way', () => {
    const [r, g, b] = invertOntoFloor([200, 0, 0], FLOOR)
    expect(r).toBeGreaterThan(g)
    expect(g).toBe(b)
  })
})

describe('installDarkCanvasFloor', () => {
  let univer: Univer | null = null
  afterEach(() => {
    univer?.dispose()
    univer = null
  })

  /** a real Univer with the render engine plugin, started so it registers its services */
  function boot(): Univer {
    univer = new Univer()
    univer.registerPlugin(UniverRenderEnginePlugin)
    // plugins start when the first unit of their type is created
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {})
    return univer
  }

  it('reaches the colour service the render engine actually draws through', () => {
    const u = boot()
    const injector = u.__getInjector()
    injector.get(ThemeService).setDarkMode(true)
    const service = injector.get(ICanvasColorService)
    // the stock inversion first: white → pure black, the bug
    expect(service.getRenderColor('#ffffff')).toBe('#000000')

    installDarkCanvasFloor({ univer: u })

    // same instance, cache cleared: white now lands on the surface tone
    expect(injector.get(ICanvasColorService)).toBe(service)
    expect(service.getRenderColor('#ffffff')).toBe(CANVAS_COLORS.dark.surfaceFloor)
    expect(service.getRenderColor('#000000')).toBe('#ffffff')
  })

  it('leaves light mode untouched', () => {
    const u = boot()
    installDarkCanvasFloor({ univer: u })
    const service = u.__getInjector().get(ICanvasColorService)
    expect(service.getRenderColor('#ffffff')).toBe('#ffffff')
    expect(service.getRenderColor('#c00000')).toBe('#c00000')
  })

  // the install swaps these private members; an upgrade that renames them
  // must fail here, not silently bring the black formula bar back
  it('still finds the private _invertAlgo and _cache on Univer’s service', () => {
    const service = new CanvasColorService(new ThemeService()) as unknown as Record<string, unknown>
    expect(typeof service._invertAlgo).toBe('function')
    expect(service._cache).toBeInstanceOf(Map)
  })
})
