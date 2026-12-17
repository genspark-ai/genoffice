import { describe, expect, it } from 'vitest'
import * as warp from '../src/renderer/text-warp'
import { warpGlyphs } from '../src/renderer/text-warp'
import type { GlyphDraw } from '../src/renderer/konva-adapter'

const glyph = (text: string, x: number): GlyphDraw => ({
  text,
  x,
  y: 0,
  fontSize: 20,
  fontFamily: 'Arial',
  fill: '#000',
  fontStyle: 'normal',
  textDecoration: '',
})
const measure = (text: string) => [...text].length * 10

describe('warpGlyphs', () => {
  it('unknown presets return null (caller keeps the straight layout)', () => {
    expect(warpGlyphs([glyph('Hi', 0)], 100, 40, { prst: 'textNoShape' }, measure)).toBeNull()
    expect(warpGlyphs([glyph('Hi', 0)], 100, 40, { prst: 'textNotAKind' }, measure)).toBeNull()
  })

  it('wave1 lifts the quarter-way character and drops the three-quarter one', () => {
    const out = warpGlyphs([glyph('abcd', 0)], 200, 40, { prst: 'textWave1' }, measure)!
    // repacked at 10px/char, centers at u=1/8,3/8,5/8,7/8: sin>0 → +y for u<0.5
    expect(out[1]!.y).toBeGreaterThan(out[2]!.y)
    expect(out[0]!.rotation).toBe(0) // waves stay upright
  })

  it('curve rotates characters along the tangent and centers the block', () => {
    const out = warpGlyphs([glyph('abcd', 0)], 200, 40, { prst: 'textCurveUp' }, measure)!
    expect(out[0]!.rotation!).toBeLessThan(0) // rising into the curve
    expect(out[3]!.rotation!).toBeGreaterThan(0)
    const centers = out.map((g) => g.x)
    expect((centers[0]! + centers[3]!) / 2).toBeCloseTo(100, 0) // centered in the box
  })

  it('an equation rides the warp as one glyph on the line of the letters around it', () => {
    const picture: GlyphDraw = {
      ...glyph('x=a/b', 20),
      y: -12,
      image: 'data:image/svg+xml,eq',
      imageW: 60,
      imageH: 44,
    }
    const out = warpGlyphs(
      [glyph('ab', 0), picture, glyph('cd', 80)],
      200,
      40,
      { prst: 'textCurveUp' },
      measure,
    )!
    // one glyph for the picture, not one for each character of its reading
    expect(out.filter((g) => g.image)).toHaveLength(1)
    expect(out.map((g) => g.text)).toEqual(['a', 'b', 'x=a/b', 'c', 'd'])
    const eq = out[2]!
    // between its neighbours along the arch, at the top of it, taking the warp's turn and stretch
    expect(eq.x).toBeGreaterThan(out[1]!.x)
    expect(eq.x).toBeLessThan(out[3]!.x)
    expect(eq.y).toBeLessThanOrEqual(Math.min(out[0]!.y, out[4]!.y))
    expect(eq.scaleX).toBeDefined()
    expect(eq.offsetX).toBe(30)
  })

  it('an equation between two lines joins the one it overlaps most, not the one its top is nearest', () => {
    const picture: GlyphDraw = {
      ...glyph('x=a/b', 20),
      y: 14,
      image: 'data:image/svg+xml,eq',
      imageW: 60,
      imageH: 44,
    }
    const second = (text: string, x: number): GlyphDraw => ({ ...glyph(text, x), y: 40 })
    const out = warpGlyphs(
      [glyph('ab', 0), second('cd', 0), picture, second('ef', 80)],
      200,
      80,
      { prst: 'textPlain' },
      measure,
    )!
    expect(out.map((g) => g.text)).toEqual(['a', 'b', 'c', 'd', 'x=a/b', 'e', 'f'])
  })

  it('triangleInverted squeezes mid-box characters via scaleY', () => {
    const out = warpGlyphs([glyph('abcd', 0)], 200, 40, { prst: 'textTriangleInverted' }, measure)!
    expect(out[1]!.scaleY!).toBeLessThan(out[0]!.scaleY!)
  })

  it('splits multi-char runs and skips whitespace glyphs', () => {
    const out = warpGlyphs([glyph('a b', 0)], 100, 40, { prst: 'textWave1' }, measure)!
    expect(out.map((g) => g.text)).toEqual(['a', 'b'])
    expect(out[1]!.x).toBeGreaterThan(out[0]!.x + 10) // the swallowed space keeps its advance
  })
})

/** where a glyph-local point lands: translate, rotate, skew, scale, offset (Konva's order) */
function land(g: GlyphDraw, lx: number, ly: number): [number, number] {
  const x = (lx - (g.offsetX ?? 0)) * (g.scaleX ?? 1)
  const y = (ly - (g.offsetY ?? 0)) * (g.scaleY ?? 1)
  const kx = x + (g.skewX ?? 0) * y
  const r = ((g.rotation ?? 0) * Math.PI) / 180
  return [g.x + kx * Math.cos(r) - y * Math.sin(r), g.y + kx * Math.sin(r) + y * Math.cos(r)]
}
const near = (p: [number, number], x: number, y: number) => {
  expect(p[0]).toBeCloseTo(x, 4)
  expect(p[1]).toBeCloseTo(y, 4)
}

describe('warpGlyphs: the kinds drawn on the preset paths', () => {
  const ST_TEXT_SHAPE_TYPE = [
    'textPlain',
    'textStop',
    'textTriangle',
    'textTriangleInverted',
    'textChevron',
    'textChevronInverted',
    'textRingInside',
    'textRingOutside',
    'textArchUp',
    'textArchDown',
    'textCircle',
    'textButton',
    'textArchUpPour',
    'textArchDownPour',
    'textCirclePour',
    'textButtonPour',
    'textCurveUp',
    'textCurveDown',
    'textCanUp',
    'textCanDown',
    'textWave1',
    'textWave2',
    'textDoubleWave1',
    'textWave4',
    'textInflate',
    'textDeflate',
    'textInflateBottom',
    'textDeflateBottom',
    'textInflateTop',
    'textDeflateTop',
    'textDeflateInflate',
    'textDeflateInflateDeflate',
    'textFadeRight',
    'textFadeLeft',
    'textFadeUp',
    'textFadeDown',
    'textSlantUp',
    'textSlantDown',
    'textCascadeUp',
    'textCascadeDown',
  ]

  it('every ST_TextShapeType value but textNoShape is drawn, with finite numbers', () => {
    expect(ST_TEXT_SHAPE_TYPE.filter((p) => !warp.drawsWarp(p))).toEqual([])
    expect(warp.drawsWarp('textNoShape')).toBe(false)
    const lines = [glyph('abcd', 0), { ...glyph('efgh', 0), y: 30 }, { ...glyph('ij', 0), y: 60 }]
    for (const prst of ST_TEXT_SHAPE_TYPE) {
      for (const input of [[glyph('abcd', 0)], lines]) {
        const out = warpGlyphs(input, 200, 120, { prst }, measure)!
        expect(out.map((g) => g.text).join(''), prst).toBe(input.map((g) => g.text).join(''))
        for (const g of out)
          for (const v of [g.x, g.y, g.rotation, g.scaleX, g.scaleY, g.skewX ?? 0])
            expect(Number.isFinite(v), prst).toBe(true)
      }
    }
  })

  it('Square stretches the line to the whole box', () => {
    const out = warpGlyphs([glyph('abcd', 0)], 200, 120, { prst: 'textPlain' }, measure)!
    near(land(out[0]!, 0, 0), 0, 0)
    near(land(out[3]!, 10, 24), 200, 120)
    expect(out[0]!.skewX).toBeCloseTo(0)
    // adj moves the top edge left and the bottom edge right
    const sheared = warpGlyphs(
      [glyph('abcd', 0)],
      200,
      120,
      { prst: 'textPlain', adj: { adj: 70000 } },
      measure,
    )!
    near(land(sheared[0]!, 0, 0), 0, 0)
    near(land(sheared[3]!, 10, 0), 120, 0)
    near(land(sheared[0]!, 0, 24), 80, 120)
  })

  it('Fade Up narrows the top edge by adj on each side, Fade Down the bottom edge', () => {
    const up = warpGlyphs([glyph('abcd', 0)], 300, 120, { prst: 'textFadeUp' }, measure)!
    // the glyph is one parallelogram: its mid-height edges are exact, its corners lean in
    near(land(up[0]!, 0, 12), 49.9995, 60)
    near(land(up[3]!, 10, 12), 250.0005, 60)
    expect(land(up[0]!, 0, 0)[0]).toBeGreaterThan(land(up[0]!, 0, 24)[0])
    expect(land(up[0]!, 0, 0)[1]).toBeCloseTo(0)
    expect(land(up[0]!, 0, 24)[1]).toBeCloseTo(120)
    const down = warpGlyphs(
      [glyph('abcd', 0)],
      300,
      120,
      { prst: 'textFadeDown', adj: { adj: 10000 } },
      measure,
    )!
    near(land(down[0]!, 0, 12), 15, 60)
    expect(land(down[0]!, 0, 0)[0]).toBeLessThan(land(down[0]!, 0, 24)[0])
  })

  it('Ring Inside runs over the far edge first and mirrors on the near edge', () => {
    const out = warpGlyphs([glyph('abcdefgh', 0)], 200, 100, { prst: 'textRingInside' }, measure)!
    // far half: upper band, reading left to right
    expect(out[1]!.y).toBeLessThan(50)
    expect(out[2]!.x).toBeGreaterThan(out[1]!.x)
    expect(land(out[1]!, 10, 12)[0]).toBeGreaterThan(land(out[1]!, 0, 12)[0])
    // near half: lower band, running back right to left, so the glyph is mirrored
    expect(out[5]!.y).toBeGreaterThan(50)
    expect(out[6]!.x).toBeLessThan(out[5]!.x)
    expect(land(out[5]!, 10, 12)[0]).toBeLessThan(land(out[5]!, 0, 12)[0])
    // glyphs stay upright: the band is 40% of the box high everywhere
    for (const g of out) {
      const [tx, ty] = land(g, 5, 0)
      const [bx, by] = land(g, 5, 24)
      expect(bx).toBeCloseTo(tx, 4)
      expect(by - ty).toBeCloseTo(40, 4)
    }
    const outside = warpGlyphs(
      [glyph('abcdefgh', 0)],
      200,
      100,
      { prst: 'textRingOutside' },
      measure,
    )!
    expect(outside[1]!.y).toBeGreaterThan(50)
    expect(land(outside[1]!, 10, 12)[0]).toBeGreaterThan(land(outside[1]!, 0, 12)[0])
    expect(land(outside[5]!, 10, 12)[0]).toBeLessThan(land(outside[5]!, 0, 12)[0])
  })

  it('a glyph at the fold of a ring keeps a sliver of area instead of an unbounded shear', () => {
    // 5 characters: the middle one sits on the right-hand end, where both axes are vertical
    const out = warpGlyphs([glyph('abcde', 0)], 200, 100, { prst: 'textRingInside' }, measure)!
    expect(Math.abs(out[2]!.rotation!)).toBeCloseTo(90, 4)
    expect(Math.abs(out[2]!.scaleY!)).toBeCloseTo((0.2 * 40) / 24, 4)
    for (const g of out) expect(Math.abs(g.skewX!)).toBeLessThanOrEqual(3)
  })

  it('Circle keeps the text size and sets the baseline on the ellipse, clockwise from the left', () => {
    // no alignment on the line is the file's default, left
    const out = warpGlyphs([glyph('abcd', 0)], 200, 200, { prst: 'textCircle' }, measure)!
    for (const g of out) {
      expect(Math.abs(g.scaleX!)).toBeCloseTo(1)
      expect(g.scaleY).toBeCloseTo(1)
      // baseline point (0.8 em down the glyph box) is on the circle
      const [bx, by] = land(g, 5, 16)
      expect(Math.hypot(bx - 100, by - 100)).toBeCloseTo(100, 0)
      // the top of the glyph points away from the centre
      const [tx, ty] = land(g, 5, 0)
      expect(Math.hypot(tx - 100, ty - 100)).toBeGreaterThan(100)
    }
    expect(out[0]!.x).toBeLessThan(10)
    expect(out[1]!.y).toBeLessThan(out[0]!.y)
    // centred text sits around the middle of the path, the right-hand side
    const centred = warpGlyphs(
      [glyph('abcd', 0)],
      200,
      200,
      { prst: 'textCircle' },
      measure,
      'center',
    )!
    expect((centred[1]!.x + centred[2]!.x) / 2).toBeGreaterThan(190)
    // text longer than the path shrinks to fit it
    const long = warpGlyphs([glyph('x'.repeat(100), 0)], 200, 200, { prst: 'textCircle' }, measure)!
    expect(long[0]!.scaleX).toBeCloseTo((2 * Math.PI * 100) / 1000, 1)
  })

  it('Arch keeps the text size on the upper half of the ellipse, Arch Down on the lower half', () => {
    // a box far larger than the text: the text must not grow to fill it
    const up = warpGlyphs([glyph('abcd', 0)], 400, 400, { prst: 'textArchUp' }, measure, 'center')!
    for (const g of up) {
      expect(g.scaleX).toBeCloseTo(1)
      expect(g.scaleY).toBeCloseTo(1)
      const [bx, by] = land(g, 5, 16)
      expect(Math.hypot(bx - 200, by - 200)).toBeCloseTo(200, 0)
      expect(by).toBeLessThan(10)
      expect(Math.hypot(...land(g, 5, 0).map((v) => v - 200))).toBeGreaterThan(200)
    }
    expect((up[1]!.x + up[2]!.x) / 2).toBeCloseTo(200, 0)
    expect(up[0]!.rotation!).toBeLessThan(0)
    expect(up[3]!.rotation!).toBeGreaterThan(0)
    // left-aligned text starts where the path does, at the left end
    const left = warpGlyphs([glyph('abcd', 0)], 400, 400, { prst: 'textArchUp' }, measure)!
    expect(left[0]!.x).toBeLessThan(10)
    expect(left[1]!.y).toBeLessThan(left[0]!.y)

    const down = warpGlyphs(
      [glyph('abcd', 0)],
      400,
      400,
      { prst: 'textArchDown' },
      measure,
      'center',
    )!
    for (const g of down) {
      expect(g.scaleX).toBeCloseTo(1)
      const [bx, by] = land(g, 5, 16)
      expect(Math.hypot(bx - 200, by - 200)).toBeCloseTo(200, 0)
      expect(by).toBeGreaterThan(390)
      // upright: tops toward the centre
      expect(land(g, 5, 0)[1]).toBeLessThan(by)
    }
    expect(down[3]!.x).toBeGreaterThan(down[0]!.x)

    // the file's angle moves the start of the arch: from the top, a quarter turn to the right
    const quarter = warpGlyphs(
      [glyph('abcd', 0)],
      400,
      400,
      { prst: 'textArchUp', adj: { adj: 16200000 } },
      measure,
    )!
    expect(quarter[0]!.x).toBeGreaterThan(200)
    expect(quarter[0]!.y).toBeLessThan(10)
  })

  it('runs of different sizes on one layout line share the path, each baseline on it', () => {
    // the smaller run starts lower in the layout: its line index keeps it on the first line
    const big = { ...glyph('ab', 0), line: 0 }
    const small = { ...glyph('cd', 20), y: 8, fontSize: 10, line: 0 }
    const out = warpGlyphs([big, small], 400, 400, { prst: 'textArchUp' }, measure, 'center')!
    expect(out.map((g) => g.text)).toEqual(['a', 'b', 'c', 'd'])
    for (const g of out) {
      expect(g.scaleX).toBeCloseTo(1)
      const [bx, by] = land(g, 5, g.fontSize * 0.8)
      expect(Math.hypot(bx - 200, by - 200)).toBeCloseTo(200, 0)
    }
    expect(out[2]!.x).toBeGreaterThan(out[1]!.x)
    expect(out[2]!.offsetY).toBeCloseTo(6)
    // a second layout line stacks inside the first by the taller size
    const two = warpGlyphs(
      [big, small, { ...glyph('ef', 0), y: 30, line: 1 }],
      400,
      400,
      { prst: 'textArchUp' },
      measure,
      'center',
    )!
    const [ex, ey] = land(two[4]!, 5, 16)
    expect(Math.hypot(ex - 200, ey - 200)).toBeCloseTo(200 - 24, 0)
  })

  it('runs of different sizes on one stretched line share its box and baseline', () => {
    const big = { ...glyph('ab', 0), line: 0 }
    const small = { ...glyph('cd', 20), y: 8, fontSize: 10, line: 0 }
    for (const prst of ['textPlain', 'textCurveUp']) {
      const out = warpGlyphs([big, small], 400, 200, { prst }, measure, 'center')!
      expect(out.map((g) => g.text)).toEqual(['a', 'b', 'c', 'd'])
      // the line box is the taller run's; the smaller run starts 0.8 * (20 - 10) lower in it
      expect(out[0]!.offsetY).toBeCloseTo(12)
      expect(out[2]!.offsetY).toBeCloseTo(4)
      expect(out[2]!.scaleY).toBeCloseTo(out[1]!.scaleY!)
    }
  })

  it('Button puts three lines on the top arc, the middle line and the bottom arc', () => {
    const out = warpGlyphs(
      [glyph('ab', 0), { ...glyph('cd', 0), y: 30 }, { ...glyph('ef', 0), y: 60 }],
      200,
      200,
      { prst: 'textButton' },
      measure,
      'center',
    )!
    expect(out[0]!.y).toBeLessThan(10)
    expect(out[0]!.rotation!).toBeLessThan(0)
    expect(out[1]!.rotation!).toBeGreaterThan(0)
    expect(out[2]!.rotation).toBeCloseTo(0)
    expect(land(out[2]!, 5, 16)[1]).toBeCloseTo(100)
    // bottom arc: baseline on the ellipse, tops toward the centre, reading left to right
    const [bx, by] = land(out[4]!, 5, 16)
    expect(Math.hypot(bx - 100, by - 100)).toBeCloseTo(100, 0)
    expect(land(out[4]!, 5, 0)[1]).toBeLessThan(by)
    expect(out[5]!.x).toBeGreaterThan(out[4]!.x)
  })

  it('the pour kinds stretch the text between the outer and the inner ellipse', () => {
    const up = warpGlyphs([glyph('abcd', 0)], 200, 200, { prst: 'textArchUpPour' }, measure)!
    for (const g of up) {
      const [tx, ty] = land(g, 5, 0)
      const [bx, by] = land(g, 5, 24)
      expect(Math.hypot(tx - 100, ty - 100)).toBeCloseTo(100, 4)
      expect(Math.hypot(bx - 100, by - 100)).toBeCloseTo(50, 4)
      expect(ty).toBeLessThan(100)
    }
    // the file's adj2 sets the inner ellipse
    const thin = warpGlyphs(
      [glyph('abcd', 0)],
      200,
      200,
      { prst: 'textArchUpPour', adj: { adj1: 10800000, adj2: 80000 } },
      measure,
    )!
    const [bx, by] = land(thin[0]!, 5, 24)
    expect(Math.hypot(bx - 100, by - 100)).toBeCloseTo(80, 4)
    // Arch Down Pour: tops on the inner ellipse (a quarter by default), below the centre
    const down = warpGlyphs([glyph('abcd', 0)], 200, 200, { prst: 'textArchDownPour' }, measure)!
    const [dx, dy] = land(down[1]!, 5, 0)
    expect(Math.hypot(dx - 100, dy - 100)).toBeCloseTo(25, 4)
    expect(dy).toBeGreaterThan(100)
    expect(down[1]!.x).toBeGreaterThan(down[0]!.x)
    const pour = warpGlyphs(
      [glyph('ab', 0), { ...glyph('cd', 0), y: 30 }, { ...glyph('ef', 0), y: 60 }],
      200,
      200,
      { prst: 'textButtonPour' },
      measure,
    )!
    // the middle line fills a band a quarter of the box high around the centre
    expect(land(pour[2]!, 5, 0)[1]).toBeCloseTo(75)
    expect(land(pour[2]!, 5, 24)[1]).toBeCloseTo(125)
    const circle = warpGlyphs(
      [glyph('abcdefgh', 0)],
      200,
      200,
      { prst: 'textCirclePour' },
      measure,
    )!
    expect(circle[0]!.x).toBeLessThan(100)
    expect(circle[1]!.y).toBeLessThan(100)
    expect(circle[5]!.y).toBeGreaterThan(100)
  })

  it('more lines than paths share the paths', () => {
    const lines = [0, 30, 60, 90].map((y, i) => ({ ...glyph('ab', 0), text: `${i}x`, y }))
    const out = warpGlyphs(lines, 200, 120, { prst: 'textPlain' }, measure)!
    expect(out.filter((g) => g.text === 'x').map((g) => Math.round(g.y))).toEqual([15, 45, 75, 105])
  })
})

describe('tiltGlyphs', () => {
  it('moves each run to where the camera puts it and gives it the turn and stretch', () => {
    const { tiltGlyphs } = warp
    const out = tiltGlyphs(
      [glyph('ab', 0), glyph('cd', 80)],
      100,
      40,
      { a: 0.5, b: 0, c: 0, d: 1 },
      measure,
    )
    // half as wide about the centre: run centres 10 and 90 land on 30 and 70
    expect(out.map((g) => g.x)).toEqual([30, 70])
    expect(out.map((g) => [g.scaleX, g.scaleY, g.rotation])).toEqual([
      [0.5, 1, 0],
      [0.5, 1, 0],
    ])
    const turned = tiltGlyphs([glyph('ab', 40)], 100, 40, { a: 0, b: 1, c: -1, d: 0 }, measure)
    expect(turned[0]!.rotation).toBeCloseTo(90)
    expect(turned[0]!.scaleY).toBeCloseTo(1)
  })
})
