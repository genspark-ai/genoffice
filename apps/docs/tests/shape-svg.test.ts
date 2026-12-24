import { describe, expect, it } from 'vitest'
import {
  custGeomBackgroundCss,
  hatchPatternSvg,
  openPathArrows,
  pathSpan,
  shapeBackgroundCss,
  shapeBackgroundImage,
  shapePaths,
  shapeTextInsetsPx,
} from '../src/renderer/editor/shape-svg'
import {
  fitInsets,
  textboxBoxStyle,
  textboxFloatPlacement,
} from '../src/renderer/editor/protected-render'

function decodedSvg(url: string | null): string {
  expect(url).toBeTruthy()
  return decodeURIComponent(url!.slice('url("data:image/svg+xml,'.length, -2))
}

function decodedCss(css: string): string {
  const match = /url\("data:image\/svg\+xml,([^"]*)"\)/.exec(css)
  expect(match).toBeTruthy()
  return decodeURIComponent(match![1]!)
}

describe('preset geometry coverage for docs shapes', () => {
  it.each(['triangle', 'star5', 'rightArrow', 'ellipse'])('%s has a path', (prst) => {
    const paths = shapePaths(prst, 100, 80)
    expect(paths).toBeTruthy()
    expect([paths!.main, paths!.fillOnly, paths!.strokeOnly].some(Boolean)).toBe(true)
  })
})

describe('straight connector rendering', () => {
  it('draws level at the vertical center without diag', () => {
    const svg = decodedSvg(shapeBackgroundImage('lineArrow', 200, 40, undefined, '112233'))
    // the line stops inside its head
    expect(svg).toContain('M 0 19 L 191.33 19')
    expect(svg).toContain('L 198 19 L')
  })

  it('flipH reverses a level line so the arrowhead lands on the left tip', () => {
    const svg = decodedSvg(
      shapeBackgroundImage('lineArrow', 200, 40, undefined, '112233', { flipH: true }),
    )
    expect(svg).toContain('M 198 19 L 6.67 19')
    expect(svg).toContain('L 0 19 L')
  })

  it('diag runs corner to corner; flipV picks the rising diagonal', () => {
    const svg = decodedSvg(
      shapeBackgroundImage('lineArrow', 200, 40, undefined, '112233', {
        diag: true,
        flipV: true,
      }),
    )
    expect(svg).toContain('M 0 38 L')
    expect(svg).toContain('L 198 0 L')
  })

  it('vert runs top to bottom down the middle of the band', () => {
    const svg = decodedSvg(
      shapeBackgroundImage('line', 12, 200, undefined, '112233', { vert: true }),
    )
    expect(svg).toContain('M 5 0 L 5 198')
  })
})

describe('authored outline width', () => {
  it('keeps the historical encoded SVG byte-identical when no width is authored', () => {
    expect(decodedSvg(shapeBackgroundImage('rect', 10, 10, '112233', '445566'))).toBe(
      '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10" viewBox="-1 -1 10 10" preserveAspectRatio="none">' +
        '<path d="M 0 0 L 8 0 L 8 8 L 0 8 Z" fill="#112233" stroke="#445566" stroke-width="2"/>' +
        '</svg>',
    )
  })

  it('uses the authored width for the main path instead of the 2px default', () => {
    const svg = decodedSvg(shapeBackgroundImage('rect', 100, 80, '4472C4', '2F5496', undefined, 3))
    expect(svg).toContain('stroke-width="3"')
    expect(svg).not.toContain('stroke-width="2"')
  })

  it('keeps the historical 2 / 2.5 defaults when no width is authored', () => {
    expect(decodedSvg(shapeBackgroundImage('rect', 100, 80, '4472C4', '2F5496'))).toContain(
      'stroke-width="2"',
    )
    expect(decodedSvg(shapeBackgroundImage('lineArrow', 200, 40, undefined, '112233'))).toContain(
      'stroke-width="2.5"',
    )
  })

  it('applies the authored width to stroke-only line paths', () => {
    const svg = decodedSvg(
      shapeBackgroundImage('lineArrow', 200, 40, undefined, '112233', undefined, 3),
    )
    expect(svg).toContain('stroke-width="3"')
  })

  it('clamps a hairline to at least 0.5px', () => {
    const svg = decodedSvg(
      shapeBackgroundImage('rect', 100, 80, '4472C4', '2F5496', undefined, 0.1),
    )
    expect(svg).toContain('stroke-width="0.5"')
  })

  it('grows the viewBox around a thick stroke so it is not clipped', () => {
    const thin = decodedSvg(shapeBackgroundImage('rect', 100, 80, '4472C4', '2F5496'))
    expect(thin).toContain('viewBox="-1 -1 100 80"')
    // stroke 8 -> inset 4.5 and the viewport grows by 2*(4.5-1) each way, so the
    // path (0..98, stroke reaching 102 / -4) stays inside -4.5..102.5
    const thick = decodedSvg(
      shapeBackgroundImage('rect', 100, 80, '4472C4', '2F5496', undefined, 8),
    )
    expect(thick).toContain('viewBox="-4.5 -4.5 107 87"')
  })

  it('threads the width through the custGeom background helper', () => {
    const css = custGeomBackgroundCss(
      { path: 'M 0 0 L 1 0 L 1 1 L 0 1 Z' },
      100,
      80,
      '4472C4',
      '2F5496',
      4,
    )
    expect(decodedCss(css)).toContain('stroke-width="4"')
  })
})

describe('shapeTextInsetsPx', () => {
  it('ellipse uses the inscribed rectangle', () => {
    const ins = shapeTextInsetsPx('ellipse', 200, 100)!
    expect(ins.l).toBeCloseTo(200 * ((1 - Math.SQRT1_2) / 2), 5)
    expect(ins.t).toBeCloseTo(100 * ((1 - Math.SQRT1_2) / 2), 5)
  })

  it('rightArrow keeps text out of the head and above/below the shaft', () => {
    // presetShapeDefinitions: x2 = r - ss/4 at the default head length
    expect(shapeTextInsetsPx('rightArrow', 240, 80)).toEqual({ l: 0, t: 20, r: 20, b: 20 })
  })

  it('scrolls inset by the curl: ss/8 on three sides, ss/16 past the rolled edge', () => {
    expect(shapeTextInsetsPx('horizontalScroll', 400, 100)).toEqual({
      l: 12.5,
      t: 12.5,
      r: 6.25,
      b: 12.5,
    })
    expect(shapeTextInsetsPx('verticalScroll', 100, 400)).toEqual({
      l: 12.5,
      t: 12.5,
      r: 12.5,
      b: 6.25,
    })
  })

  it('aspect-pinned presets follow the pinned adjust', () => {
    const hex = shapeTextInsetsPx('hexagon', 400, 100)!
    expect(hex.l).toBeCloseTo(41.667, 2)
    expect(hex.t).toBeCloseTo(10.417, 2)
    const tall = shapeTextInsetsPx('hexagon', 100, 400)!
    expect(tall.l).toBeCloseTo(16.667, 2)
    expect(tall.t).toBeCloseTo(66.667, 2)
    expect(shapeTextInsetsPx('plus', 400, 100)).toEqual({ l: 0, t: 25, r: 0, b: 25 })
    expect(shapeTextInsetsPx('chevron', 100, 400)).toEqual({ l: 0, t: 0, r: 0, b: 0 })
  })

  it('roundRect family insets by the corner radius chord', () => {
    const r = shapeTextInsetsPx('roundRect', 400, 100)!
    expect(r.l).toBeCloseTo(4.882, 2)
    expect(shapeTextInsetsPx('round2SameRect', 400, 100)!.b).toBe(0)
  })

  it('plain rect has no geometry insets', () => {
    expect(shapeTextInsetsPx('rect', 200, 100)).toBeNull()
  })
})

describe('textboxBoxStyle geometry padding', () => {
  it('adds the ellipse text rect to the declared insets', () => {
    const style = textboxBoxStyle({
      paras: [],
      prst: 'ellipse',
      widthPx: 200,
      heightPx: 100,
      fill: '2E6E9E',
    })
    const k = (1 - Math.SQRT1_2) / 2
    const top = Math.round((4.8 + 100 * k) * 100) / 100
    const left = Math.round((9.6 + 200 * k) * 100) / 100
    expect(style).toContain(`padding:${top}px ${left}px ${top}px ${left}px`)
  })

  it('plain textboxes keep the default insets', () => {
    const style = textboxBoxStyle({ paras: [] })
    expect(style).toContain('padding:4.8px 9.6px 4.8px 9.6px')
  })

  it('draws a preset shape outline at its authored a:ln width', () => {
    const style = textboxBoxStyle({
      paras: [],
      prst: 'ellipse',
      widthPx: 200,
      heightPx: 100,
      fill: '2E6E9E',
      borderColor: '2F5496',
      borderWidthPx: 3,
    })
    expect(decodedCss(style)).toContain('stroke-width="3"')
  })

  it('draws a custGeom shape outline at its authored a:ln width', () => {
    const style = textboxBoxStyle({
      paras: [],
      pathData: { path: 'M 0 0 L 1 0 L 1 1 L 0 1 Z' },
      widthPx: 100,
      heightPx: 80,
      fill: '2E6E9E',
      borderColor: '2F5496',
      borderWidthPx: 2,
    })
    expect(decodedCss(style)).toContain('stroke-width="2"')
  })
})

describe('a dashed straight line', () => {
  it('draws its dashes in multiples of the stroke width', () => {
    const svg = (dash?: 'dashed' | 'dotted') =>
      decodedSvg(shapeBackgroundImage('line', 200, 12, undefined, 'BFBFBF', { dash }, 2))
    expect(svg('dashed')).toContain('stroke-dasharray="6 2"')
    expect(svg('dotted')).toContain('stroke-dasharray="2 2"')
    expect(svg()).not.toContain('stroke-dasharray')
  })

  it('dashes a bent or curved connector, a closed shape and a custom outline the same way', () => {
    for (const prst of ['lineBent', 'lineCurved', 'triangle']) {
      const svg = (dash?: 'dashed' | 'dotted') =>
        decodedSvg(shapeBackgroundImage(prst, 200, 80, undefined, 'BFBFBF', { dash }, 2))
      expect(svg('dashed'), prst).toContain('stroke-dasharray="6 2"')
      expect(svg(), prst).not.toContain('stroke-dasharray')
    }
    const custom = (dash?: 'dashed' | 'dotted') =>
      decodedCss(
        custGeomBackgroundCss(
          { path: 'M 0 0 L 1 1' },
          200,
          80,
          undefined,
          'BFBFBF',
          2,
          undefined,
          dash,
        ),
      )
    expect(custom('dotted')).toContain('stroke-dasharray="2 2"')
    expect(custom()).not.toContain('stroke-dasharray')
    // a shape without an outline has nothing to dash
    expect(
      decodedSvg(
        shapeBackgroundImage('triangle', 200, 80, 'FF0000', undefined, { dash: 'dashed' }),
      ),
    ).not.toContain('stroke-dasharray')
  })
})

describe('pattern-filled line stroke', () => {
  const svg = (prst: string) =>
    decodedSvg(
      shapeBackgroundImage('line', 124, 12, undefined, '000000', {
        hatch: { prst, bg: 'FFFFFF' },
      }),
    )

  it('strokes a diagonal hatch preset through a tiling pattern over its background', () => {
    const wide = svg('wdUpDiag')
    // the 8pt tile, in px
    expect(wide).toContain('<defs><pattern id="lh" width="10.67" height="10.67"')
    expect(wide).toContain('<rect width="10.67" height="10.67" fill="#FFFFFF"/>')
    expect(wide).toContain('stroke="url(#lh)"')
    // upward: each stroke runs from the tile's bottom to its top, left to right
    expect(wide).toContain('M 0 10.67 L 10.67 0')
    expect(svg('ltDnDiag')).toContain('M 0 0 L 5.33 5.33')
  })

  it('draws the presets it has no tile for in the foreground colour', () => {
    const solid = svg('pct50')
    expect(solid).not.toContain('<pattern')
    expect(solid).toContain('stroke="#000000"')
    expect(hatchPatternSvg({ prst: 'pct50' }, '000000')).toBeNull()
  })
})

describe('adjusted presets and open outlines', () => {
  it('draws an arc between its own adjusted angles', () => {
    const plain = shapePaths('arc', 100, 100)!.strokeOnly!
    const short = shapePaths('arc', 100, 100, { adj1: 0, adj2: 2700000 })!.strokeOnly!
    expect(short).not.toBe(plain)
    // 0 to 45 degrees: from the right-hand end of the horizontal axis, one segment
    expect(short.startsWith('M 100 50 C')).toBe(true)
    expect(short.match(/C/g)).toHaveLength(1)
  })

  it('puts an arrowhead on the ends the outline declares, along the end tangents', () => {
    // 1px line: sized as a 2pt one, 8 long and 8 wide; the line laps 1pt into the head
    expect(openPathArrows('M 0 0 L 100 0', 'tail', 1)).toEqual({
      strokeOnly: 'M 0 0 L 93.33 0',
      heads: 'M 92 4 L 100 0 L 92 -4 Z',
    })
    expect(openPathArrows('M 0 0 L 100 0', 'head', 1)).toEqual({
      strokeOnly: 'M 6.67 0 L 100 0',
      heads: 'M 8 -4 L 0 0 L 8 4 Z',
    })
    expect(openPathArrows('M 0 0 L 100 0', 'both', 1).heads.match(/M/g)).toHaveLength(2)
    const heads = (ends?: 'both') =>
      decodedSvg(shapeBackgroundImage('arc', 70, 50, undefined, '000000', { ends }, 1)).match(
        /<path [^>]*fill="#000000" stroke="none"/g,
      )?.length ?? 0
    expect(heads('both') - heads()).toBe(1)
    // a closed shape has no ends
    const closed = (ends?: 'both') =>
      decodedSvg(shapeBackgroundImage('triangle', 70, 50, undefined, '000000', { ends }, 1))
    expect(closed('both')).toBe(closed())
  })
})

describe('insets of a shape smaller than them', () => {
  it('scales two opposite insets down to the extent, and leaves fitting ones alone', () => {
    expect(fitInsets(9.6, 9.6, 5)).toEqual([2.5, 2.5])
    expect(fitInsets(9.6, 9.6, 100)).toEqual([9.6, 9.6])
    expect(fitInsets(9.6, 9.6)).toEqual([9.6, 9.6])
  })

  it('a textless 5px dot keeps its size; a text box keeps its insets', () => {
    const dot = textboxBoxStyle({
      paras: [],
      prst: 'ellipse',
      widthPx: 5,
      heightPx: 5,
      fill: '000000',
    })
    expect(dot).toContain('padding:2.5px 2.5px 2.5px 2.5px')
    const label = textboxBoxStyle({ paras: [{ runs: [{ text: 'O' }] }], widthPx: 5, heightPx: 5 })
    expect(label).toContain('padding:4.8px 9.6px 4.8px 9.6px')
  })
})

describe('grab band of a level line', () => {
  it('is centred on the y the line is authored at, like a vertical line on its x', () => {
    const line = { paras: [], prst: 'line', floating: true, widthPx: 20, heightPx: 12 }
    const at = { offsetXEmu: 0, offsetYEmu: 30 * 9525 }
    expect(textboxFloatPlacement({ ...line, ...at, lineFlat: true })).toContain('top:24.0px')
    expect(textboxFloatPlacement({ ...line, ...at })).toContain('top:30.0px')
  })
})

describe('a shape smaller than the path margin', () => {
  const ARITY: Record<string, number> = { M: 2, L: 2, A: 7, C: 6, Q: 4, Z: 0 }
  /** viewBox, and the box the path's end points and arc radii span */
  const geometry = (image: string | null) => {
    const svg = decodedSvg(image)
    const [vx, vy, vw, vh] = /viewBox="([^"]+)"/.exec(svg)![1].split(' ').map(Number)
    const tokens = /<path d="([^"]+)"/.exec(svg)![1].split(' ')
    const xs: number[] = []
    const ys: number[] = []
    let rx = 0
    let ry = 0
    for (let i = 0; i < tokens.length;) {
      const n = ARITY[tokens[i]]
      const args = tokens.slice(i + 1, i + 1 + n).map(Number)
      if (tokens[i] === 'A') {
        rx = Math.max(rx, args[0])
        ry = Math.max(ry, args[1])
      }
      for (let k = tokens[i] === 'A' ? 5 : 0; k + 1 < n; k += 2) {
        xs.push(args[k])
        ys.push(args[k + 1])
      }
      i += 1 + n
    }
    const cx = (Math.min(...xs) + Math.max(...xs)) / 2
    const cy = (Math.min(...ys) + Math.max(...ys)) / 2
    return {
      view: { x0: vx, y0: vy, x1: vx + vw, y1: vy + vh, w: vw, h: vh },
      path: {
        x0: Math.min(...xs, cx - rx),
        y0: Math.min(...ys, cy - ry),
        x1: Math.max(...xs, cx + rx),
        y1: Math.max(...ys, cy + ry),
      },
    }
  }
  const inside = (g: ReturnType<typeof geometry>, strokeHalf: number) => {
    expect(g.path.x0 - strokeHalf).toBeGreaterThanOrEqual(g.view.x0 - 0.011)
    expect(g.path.y0 - strokeHalf).toBeGreaterThanOrEqual(g.view.y0 - 0.011)
    expect(g.path.x1 + strokeHalf).toBeLessThanOrEqual(g.view.x1 + 0.011)
    expect(g.path.y1 + strokeHalf).toBeLessThanOrEqual(g.view.y1 + 0.011)
  }

  it('draws a filled 5px dot whole, across its box', () => {
    const g = geometry(shapeBackgroundImage('ellipse', 5, 5, '000000'))
    expect(g.view).toMatchObject({ x0: 0, y0: 0, w: 5, h: 5 })
    expect(g.path).toEqual({ x0: 0, y0: 0, x1: 5, y1: 5 })
  })

  it('keeps a thin outline of a 5px dot inside the box', () => {
    const g = geometry(shapeBackgroundImage('ellipse', 5, 5, '000000', '000000', undefined, 0.67))
    expect(g.view.w).toBeCloseTo(5, 1)
    expect(g.view.h).toBeCloseTo(5, 1)
    expect(g.path.x1 - g.path.x0).toBeCloseTo(5 - 0.67, 1)
    inside(g, 0.67 / 2)
  })

  it('fits each axis on its own, and a wide outline on a small box', () => {
    const narrow = geometry(shapeBackgroundImage('ellipse', 4, 30, '000000', '000000'))
    expect(narrow.path).toEqual({ x0: 0, y0: 0, x1: 2, y1: 28 })
    expect(narrow.view).toMatchObject({ x0: -1, y0: -1, w: 4, h: 30 })
    const wide = geometry(shapeBackgroundImage('rect', 6, 6, '000000', '000000', undefined, 4))
    inside(wide, 2)
    expect(pathSpan(9.9, 10)).toEqual({ w: 9.9, h: 8, padX: 0, padY: 1 })
  })
})

describe('arrowheads (Word probe 2026-12-23)', () => {
  const PT = 96 / 72
  const tri = (d: string) =>
    d
      .split(' Z')
      .filter(Boolean)
      .map((t) => t.trim().split(' ').map(Number).filter(Number.isFinite))
  /** [length, width] of each triangle: tip is the middle point */
  const sizes = (d: string) =>
    tri(d).map(([ax, ay, tx, ty, bx, by]) => [
      Math.round((Math.hypot(tx - (ax + bx) / 2, ty - (ay + by) / 2) / PT) * 10) / 10,
      Math.round((Math.hypot(ax - bx, ay - by) / PT) * 10) / 10,
    ])

  it('sizes a head by the 2 / 3 / 5 multiples of a line at least 2pt wide', () => {
    const at = (strokePt: number, tail?: { w?: 'sm' | 'lg'; len?: 'sm' | 'lg' }) =>
      sizes(openPathArrows('M 0 0 L 300 0', 'tail', strokePt * PT, { tail }).heads)[0]
    // measured in Word: 0.5pt sm/sm, 0.5pt and 0.75pt w sm, 1pt len lg
    expect(at(0.5, { w: 'sm', len: 'sm' })).toEqual([4, 4])
    expect(at(0.5, { w: 'sm' })).toEqual([6, 4])
    expect(at(0.75, { w: 'sm' })).toEqual([6, 4])
    expect(at(1, { len: 'lg' })).toEqual([10, 6])
    expect(at(1)).toEqual([6, 6])
    expect(at(3)).toEqual([9, 9])
  })

  it('fills the heads in the line colour, outside the dash pattern', () => {
    const svg = decodedSvg(
      shapeBackgroundImage('lineArrowDouble', 200, 40, undefined, '112233', { dash: 'dashed' }, 1),
    )
    const paths = svg.match(/<path [^>]*>/g)!
    expect(paths).toHaveLength(2)
    expect(paths[0]).toContain('stroke-dasharray')
    expect(paths[0]).toContain('fill="none"')
    expect(paths[1]).toMatch(/fill="#112233" stroke="none"\/>$/)
    expect(paths[1].match(/Z/g)).toHaveLength(2)
  })

  it('aims the head of a curve along the chord of its own length and cuts the curve short', () => {
    const { strokeOnly, heads } = openPathArrows('M 0 0 C 0 -40 60 -40 60 0', 'both', 1)
    const [[, , hx, hy], [, , tx, ty]] = tri(heads)
    expect([hx, hy, tx, ty]).toEqual([0, 0, 60, 0])
    for (const [length, width] of sizes(heads)) {
      expect(length).toBeCloseTo(6, 1)
      expect(width).toBeCloseTo(6, 1)
    }
    const n = strokeOnly.split(' ').map(Number).filter(Number.isFinite)
    expect(Math.hypot(n[0], n[1])).toBeCloseTo(8 - PT, 1)
    expect(Math.hypot(n[n.length - 2] - 60, n[n.length - 1])).toBeCloseTo(8 - PT, 1)
  })

  const line = { diag: true, endSizes: { tail: { w: 'sm' as const } } }
  const overlayOf = (css: string) => ({
    svg: decodeURIComponent(/--shape-heads:url\("data:image\/svg\+xml,([^"]*)"\)/.exec(css)![1]),
    x: /--shape-heads-x:(-[\d.]+)%/.exec(css)![1],
    y: /--shape-heads-y:(-[\d.]+)%/.exec(css)![1],
  })

  it('draws the heads of a box without text in a layer that reaches past the box', () => {
    const inBox = shapeBackgroundCss('lineArrow', 100, 50, undefined, '000000', line, 1)!
    expect(inBox).not.toContain('--shape-heads')
    const css = shapeBackgroundCss(
      'lineArrow',
      100,
      50,
      undefined,
      '000000',
      { ...line, headsOverlay: true },
      1,
    )!
    // the background keeps the line alone
    expect(decodedCss(css).match(/<path /g)).toHaveLength(1)
    const over = overlayOf(css)
    const head = /<path d="([^"]*)" fill="#000000" stroke="none"\/>/.exec(over.svg)![1]
    expect(decodedCss(inBox)).toContain(head)
    // the layer grows by the same share of the box on every side as its viewBox does
    const [vx, vy, vw, vh] = /viewBox="([^"]*)"/.exec(over.svg)![1].split(' ').map(Number)
    const [bx, by, bw, bh] = /viewBox="([^"]*)"/.exec(decodedCss(css))![1].split(' ').map(Number)
    expect((bx - vx) / bw).toBeCloseTo(-Number(over.x) / 100, 3)
    expect((by - vy) / bh).toBeCloseTo(-Number(over.y) / 100, 3)
    expect(vw).toBeCloseTo(bw + 2 * (bx - vx), 2)
    expect(vh).toBeCloseTo(bh + 2 * (by - vy), 2)
    // the whole head lies inside the layer
    const pts = head.split(' ').map(Number).filter(Number.isFinite)
    for (let i = 0; i < pts.length; i += 2) {
      expect(pts[i]).toBeLessThan(vx + vw)
      expect(pts[i + 1]).toBeLessThan(vy + vh)
    }
  })

  it('leaves a shape without arrowheads as it was', () => {
    const plain = { dash: 'dashed' as const, adjust: { adj1: 0, adj2: 2700000 } }
    for (const prst of ['line', 'arc', 'rect', 'leftBrace'])
      expect(
        shapeBackgroundCss(prst, 70, 50, 'AABBCC', '000000', { ...plain, headsOverlay: true }, 1, {
          h: true,
        }),
      ).toBe(shapeBackgroundCss(prst, 70, 50, 'AABBCC', '000000', plain, 1, { h: true }))
    expect(decodedSvg(shapeBackgroundImage('line', 200, 40, undefined, '112233'))).toBe(
      '<svg xmlns="http://www.w3.org/2000/svg" width="200" height="40" viewBox="-1 -1 200 40" preserveAspectRatio="none">' +
        '<path d="M 0 19 L 198 19" fill="none" stroke="#112233" stroke-width="2.5"/>' +
        '</svg>',
    )
  })

  it('lets the head layer out of a box without text only', () => {
    const arrow = {
      paras: [],
      prst: 'lineArrow',
      borderColor: '000000',
      widthPx: 100,
      heightPx: 12,
      floating: true,
    }
    const style = textboxBoxStyle(arrow as never)
    expect(style).toContain('--shape-heads:')
    expect(style).toContain('overflow:visible')
    expect(style).not.toContain('position:relative')
    expect(textboxBoxStyle(arrow as never, { editorChrome: true })).toContain('position:relative')
    // an empty paragraph is stored as one run without text
    const emptyRun = { ...arrow, paras: [{ runs: [{ text: '' }] }] }
    expect(textboxBoxStyle(emptyRun as never)).toContain('--shape-heads:')
    const withText = { ...arrow, paras: [{ runs: [{ text: 'a' }] }] }
    const kept = textboxBoxStyle(withText as never)
    expect(kept).not.toContain('--shape-heads')
    expect(kept).not.toContain('overflow:visible')
    expect(decodedCss(kept).match(/<path /g)).toHaveLength(2)
    const plain = textboxBoxStyle({ ...arrow, prst: 'line' } as never)
    expect(plain).not.toContain('--shape-heads')
    expect(plain).not.toContain('overflow:visible')
  })
})
