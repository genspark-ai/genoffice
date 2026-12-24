import { describe, it, expect, vi, afterEach } from 'vitest'
import {
  overlayShadowCaster,
  overlayShadowPath,
  shadowToKonva,
  shapeGlowOverlay,
  shapeShadowOverlay,
} from '../src/renderer/konva-adapter'

const scaled = { color: '#00000066', blurPx: 6, offsetX: 0, offsetY: 0, scaleX: 1.02, scaleY: 1.02 }
const stroke = { color: '#00AA88', widthPx: 6, widthPt: 4.5 }

describe('overlayShadowCaster', () => {
  it('a filled shape casts its silhouette', () => {
    const fill = { kind: 'solid', color: '#FFFFFF' } as const
    expect(overlayShadowCaster({ fill, stroke, shadow: scaled })).toEqual({})
  })

  it('an unfilled shape casts only its outline', () => {
    expect(overlayShadowCaster({ fill: { kind: 'none' }, stroke, shadow: scaled })).toEqual({
      outlinePx: 6,
    })
  })

  it('an unfilled shape without an outline casts nothing', () => {
    expect(overlayShadowCaster({ fill: { kind: 'none' }, shadow: scaled })).toBeNull()
  })
})

describe('overlayShadowPath', () => {
  const shape = { pathData: 'M0 0L9 0', fillPathData: 'M0 0L9 9Z', strokePathData: 'M0 5L9 5' }

  it('an outline traces every stroked path', () => {
    expect(overlayShadowPath(shape, true)).toBe('M0 0L9 0 M0 5L9 5')
    expect(overlayShadowPath({ fillPathData: 'M0 0L9 9Z' }, true)).toBe('M0 0L9 9Z')
  })

  it('a silhouette traces the filled path', () => {
    expect(overlayShadowPath(shape, false)).toBe('M0 0L9 9Z')
  })
})

describe('shapeShadowOverlay', () => {
  afterEach(() => vi.unstubAllGlobals())

  function paint(outlinePx?: number) {
    class FakePath {
      ellipse() {}
    }
    vi.stubGlobal('Path2D', FakePath)
    const ctx = {
      scale: vi.fn(),
      translate: vi.fn(),
      transform: vi.fn(),
      fill: vi.fn(),
      stroke: vi.fn(),
      lineWidth: 0,
    }
    const spy = vi
      .spyOn(HTMLCanvasElement.prototype, 'getContext')
      .mockReturnValue(ctx as unknown as CanvasRenderingContext2D)
    // distinct box per call: overlays are cached by shadow + geometry + size
    const w = outlinePx ? 220 : 200
    const ov = shapeShadowOverlay(scaled, { kind: 'ellipse', w, h: 90 }, w, 90, outlinePx)
    spy.mockRestore()
    return { ctx, ov }
  }

  it('strokes the outline for an unfilled shape instead of filling the silhouette', () => {
    const { ctx, ov } = paint(6)
    expect(ov?.under).toBe(true)
    expect(ctx.stroke).toHaveBeenCalledTimes(1)
    expect(ctx.fill).not.toHaveBeenCalled()
    expect(ctx.lineWidth).toBe(6)
  })

  it('fills the silhouette for a filled shape', () => {
    const { ctx } = paint()
    expect(ctx.fill).toHaveBeenCalledTimes(1)
    expect(ctx.stroke).not.toHaveBeenCalled()
  })

  it("blurs by PowerPoint's gaussian for the radius at any device ratio", () => {
    vi.stubGlobal('devicePixelRatio', 2)
    class FakePath {
      rect() {}
      addPath() {}
    }
    vi.stubGlobal('Path2D', FakePath)
    const ctx = {
      scale: vi.fn(),
      translate: vi.fn(),
      transform: vi.fn(),
      clip: vi.fn(),
      fill: vi.fn(),
      filter: '',
      shadowBlur: 0,
    }
    const spy = vi
      .spyOn(HTMLCanvasElement.prototype, 'getContext')
      .mockReturnValue(ctx as unknown as CanvasRenderingContext2D)
    const geom = { kind: 'rect', w: 60, h: 30 } as const
    shapeShadowOverlay({ ...scaled, blurPx: 25 }, geom, 60, 30)
    expect(ctx.filter).toBe('blur(18px)')
    shapeShadowOverlay(
      { color: '#000000', blurPx: 25, offsetX: 0, offsetY: 0, inner: true },
      geom,
      60,
      30,
    )
    expect(ctx.shadowBlur).toBe(36)
    spy.mockRestore()
  })
})

describe('outer shadow and glow', () => {
  it("a shadow's canvas blur is twice PowerPoint's gaussian for the radius", () => {
    const flat = shadowToKonva({ color: '#00000080', blurPx: 25, offsetX: 3, offsetY: 4 })
    expect(flat).toMatchObject({ shadowBlur: 18, shadowOffsetX: 3, shadowOffsetY: 4 })
  })

  it('glow canvases are kept by the bytes they hold, one set per device ratio', () => {
    class FakePath {
      rect() {}
    }
    vi.stubGlobal('Path2D', FakePath)
    const ctx = new Proxy({}, { get: () => () => {}, set: () => true })
    const spy = vi
      .spyOn(HTMLCanvasElement.prototype, 'getContext')
      .mockReturnValue(ctx as unknown as CanvasRenderingContext2D)
    const glow = { color: '#FF000066', blurPx: 30 }
    const at = (w: number) =>
      shapeGlowOverlay(glow, { kind: 'rect', w, h: 900 }, w, 900, { strokePx: 0, filled: true })
    vi.stubGlobal('devicePixelRatio', 2)
    const first = at(1500)!
    expect(first.canvas.width * first.canvas.height * 4).toBeGreaterThan(20 * 1024 * 1024)
    expect(at(1500)).toBe(first)
    vi.stubGlobal('devicePixelRatio', 1)
    expect(at(1500)!.canvas.width).toBeLessThan(first.canvas.width)
    vi.stubGlobal('devicePixelRatio', 2)
    // a drag through many sizes: the early ones are let go, the latest stays
    for (let w = 1501; w < 1520; w++) at(w)
    expect(at(1519)).toBe(at(1519))
    expect(at(1500)).not.toBe(first)
    spy.mockRestore()
    vi.unstubAllGlobals()
  })

  it('with no canvas to draw the grown glow on, the glow stays a zero-offset shadow', () => {
    const glow = { color: '#FF000066', blurPx: 10 }
    const geom = { kind: 'rect', w: 40, h: 20 } as const
    expect(shapeGlowOverlay(glow, geom, 40, 20, { strokePx: 0, filled: true })).toBeNull()
    expect(shadowToKonva(undefined, glow)).toMatchObject({ shadowBlur: 10, shadowOffsetX: 0 })
  })
})
