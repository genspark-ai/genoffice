import { describe, it, expect } from 'vitest'
import {
  isConnectorPreset,
  connectorPoints,
  presetPolygon,
  presetPath,
  isPillPreset,
} from '../src/preset-geometry'

describe('connectorPoints', () => {
  it('straight connector runs corner to corner; flip mirrors direction', () => {
    expect(connectorPoints('straightConnector1', 100, 50, false, false)).toEqual([0, 0, 100, 50])
    expect(connectorPoints('line', 100, 50, true, false)).toEqual([100, 0, 0, 50])
    expect(connectorPoints('line', 100, 50, false, true)).toEqual([0, 50, 100, 0])
  })

  it('bentConnector3 has two elbows at adj1 fraction of width', () => {
    const pts = connectorPoints('bentConnector3', 200, 100, false, false, { adj1: 25000 })
    expect(pts).toEqual([0, 0, 50, 0, 50, 100, 200, 100])
  })

  it('bentConnector2 has one elbow', () => {
    expect(connectorPoints('bentConnector2', 200, 100, false, false)).toEqual([
      0, 0, 200, 0, 200, 100,
    ])
  })

  it('isConnectorPreset recognizes connector presets only', () => {
    for (const p of ['line', 'straightConnector1', 'bentConnector3', 'curvedConnector4']) {
      expect(isConnectorPreset(p)).toBe(true)
    }
    for (const p of ['rect', 'ellipse', 'triangle', undefined]) {
      expect(isConnectorPreset(p)).toBe(false)
    }
  })
})

describe('presetPolygon', () => {
  const inBounds = (pts: number[], w: number, h: number) => {
    for (let i = 0; i < pts.length; i += 2) {
      expect(pts[i]!).toBeGreaterThanOrEqual(-0.01)
      expect(pts[i]!).toBeLessThanOrEqual(w + 0.01)
      expect(pts[i + 1]!).toBeGreaterThanOrEqual(-0.01)
      expect(pts[i + 1]!).toBeLessThanOrEqual(h + 0.01)
    }
  }

  it('triangle apex follows adj', () => {
    expect(presetPolygon('triangle', 100, 80)).toEqual([50, 0, 100, 80, 0, 80])
    expect(presetPolygon('triangle', 100, 80, { adj: 0 })).toEqual([0, 0, 100, 80, 0, 80])
  })

  it('diamond / flowChartDecision are midpoint quads', () => {
    expect(presetPolygon('diamond', 100, 60)).toEqual([50, 0, 100, 30, 50, 60, 0, 30])
    expect(presetPolygon('flowChartDecision', 100, 60)).toEqual(presetPolygon('diamond', 100, 60))
  })

  it('rightArrow head/shaft follow adj1/adj2 and stay in bounds', () => {
    const pts = presetPolygon('rightArrow', 200, 100)! // defaults adj1=adj2=50000
    inBounds(pts, 200, 100)
    // The arrow tip is at the right-edge midpoint
    expect(pts).toContain(200)
    // head length = min(w, ss*0.5) = 50 → head starts at x=150
    expect(pts[2]).toBe(150)
    // shaft thickness = h*0.5 → top edge y=25
    expect(pts[1]).toBe(25)
  })

  it('chevron / homePlate / hexagon / star5 stay within bounds', () => {
    for (const p of [
      'chevron',
      'homePlate',
      'hexagon',
      'star5',
      'parallelogram',
      'trapezoid',
      'octagon',
      'plus',
    ]) {
      const pts = presetPolygon(p, 120, 90)
      expect(pts, p).toBeTruthy()
      inBounds(pts!, 120, 90)
      expect(pts!.length).toBeGreaterThanOrEqual(6)
    }
  })

  it('unsupported presets return null (rect fallback upstream)', () => {
    expect(presetPolygon('rect', 100, 100)).toBeNull()
    expect(presetPolygon('cloudCallout', 100, 100)).toBeNull()
    expect(presetPolygon(undefined, 100, 100)).toBeNull()
  })

  it('pill presets flagged for cornerRadius rendering', () => {
    expect(isPillPreset('flowChartTerminator')).toBe(true)
    expect(isPillPreset('roundRect')).toBe(false)
  })

  it('snip1Rect cuts top-right corner by adj fraction of short side', () => {
    expect(presetPolygon('snip1Rect', 200, 100, { adj: 20000 })).toEqual([
      0, 0, 180, 0, 200, 20, 200, 100, 0, 100,
    ])
  })

  it('notchedRightArrow has tail notch at mid height', () => {
    const pts = presetPolygon('notchedRightArrow', 200, 100)!
    inBounds(pts, 200, 100)
    // The last point is the notch (x>0, y=h/2)
    expect(pts[pts.length - 1]).toBe(50)
    expect(pts[pts.length - 2]).toBeGreaterThan(0)
  })

  it('new polygon presets stay in bounds and are non-trivial', () => {
    for (const p of [
      'snip2SameRect',
      'snip2DiagRect',
      'halfFrame',
      'corner',
      'diagStripe',
      'lightningBolt',
      'flowChartPreparation',
      'flowChartManualInput',
      'flowChartManualOperation',
      'flowChartOffpageConnector',
      'flowChartExtract',
      'flowChartMerge',
      'flowChartCollate',
      'gear6',
      'quadArrow',
      'bentArrow',
      'irregularSeal1',
      'irregularSeal2',
      'star7',
      'star10',
      'star12',
      'star16',
      'star24',
      'star32',
    ]) {
      const pts = presetPolygon(p, 120, 90)
      expect(pts, p).toBeTruthy()
      inBounds(pts!, 120, 90)
      expect(pts!.length, p).toBeGreaterThanOrEqual(6)
    }
  })

  it('star7 has 14 vertices', () => {
    expect(presetPolygon('star7', 100, 100)!.length).toBe(28)
  })

  it('mathNotEqual is a 20-vertex polygon: two bars crossed by a slash', () => {
    const pts = presetPolygon('mathNotEqual', 200, 100)!
    expect(pts.length).toBe(40)
    const xs = pts.filter((_, i) => i % 2 === 0)
    const ys = pts.filter((_, i) => i % 2 === 1)
    // bars span hc±36.745%w and y 20.6..79.4; slash tips reach y=0 and y=h
    expect(Math.min(...xs)).toBeCloseTo(200 / 2 - 200 * 0.36745, 1)
    expect(Math.min(...ys)).toBe(0)
    expect(Math.max(...ys)).toBe(100)
    // default 110° slash leans right at the top
    const topXs = pts.filter((_, i) => i % 2 === 0 && pts[i + 1] === 0)
    const botXs = pts.filter((_, i) => i % 2 === 0 && pts[i + 1] === 100)
    expect(Math.min(...topXs)).toBeGreaterThan(Math.max(...botXs))
  })

  it('wedgeRectCallout default puts tail on bottom edge toward tip', () => {
    const pts = presetPolygon('wedgeRectCallout', 100, 100)!
    // tip = (50-20.833, 50+62.5) = (29.17, 112.5): may exceed the box (tail tip)
    expect(pts).toContain(112.5)
    expect(pts.length).toBe(14)
  })
})

describe('presetPath', () => {
  const nums = (d: string) =>
    d
      .split(' ')
      .filter((t) => Number.isFinite(Number(t)))
      .map(Number)
  const inBox = (d: string, w: number, h: number, slack = 0.01) => {
    const v = nums(d)
    for (let i = 0; i < v.length; i += 2) {
      expect(v[i]!).toBeGreaterThanOrEqual(-w * 0.2 - slack)
      expect(v[i]!).toBeLessThanOrEqual(w * 1.2 + slack)
      expect(v[i + 1]!).toBeGreaterThanOrEqual(-h * 0.2 - slack)
      expect(v[i + 1]!).toBeLessThanOrEqual(h * 1.2 + slack)
    }
  }

  it('pie default sweeps 0°→270° from center', () => {
    const r = presetPath('pie', 100, 100)!
    expect(r.path).toMatch(/^M 50 50 L 100 50 C /)
    expect(r.path).toMatch(/Z$/)
  })

  it('pieWedge is the quarter disc centred on the bottom right corner', () => {
    const r = presetPath('pieWedge', 100, 80)!
    expect(r.path).toMatch(/^M 0 80 C /)
    expect(r.path).toMatch(/ 100 0 L 100 80 Z$/)
  })

  it('arc yields stroke-only arc + fill-only pie', () => {
    const r = presetPath('arc', 100, 100)!
    expect(r.strokePath).toMatch(/^M /)
    expect(r.strokePath).not.toMatch(/Z/)
    expect(r.fillPath).toMatch(/^M 50 50/)
    expect(r.fillPath).toMatch(/Z$/)
  })

  it('arc ends sit on the rays its adjust angles name, on a box that is not square', () => {
    const ends = (d: string) => {
      const n = d.split(' ').map(Number).filter(Number.isFinite)
      return { start: [n[0], n[1]], end: [n[n.length - 2], n[n.length - 1]] }
    }
    // Word, 200 x 80 px box, 45 -> 180 degrees: starts 37.1 px right of and below the centre
    const wide = ends(presetPath('arc', 200, 80, { adj1: 2700000, adj2: 10800000 })!.strokePath!)
    expect(wide.start[0]).toBeCloseTo(137.14, 1)
    expect(wide.start[1]).toBeCloseTo(77.14, 1)
    expect(wide.end[0]).toBeCloseTo(0, 1)
    expect(wide.end[1]).toBeCloseTo(40, 1)
    // Word, 70 x 50 px box: start 21.28 right / 19.85 above the centre, end 34.97 right / 0.89 below
    const small = ends(presetPath('arc', 70, 50, { adj1: 19019818, adj2: 87460 })!.strokePath!)
    expect(small.start[0] - 35).toBeCloseTo(21.28, 1)
    expect(small.start[1] - 25).toBeCloseTo(-19.85, 1)
    expect(small.end[0] - 35).toBeCloseTo(34.97, 1)
    expect(small.end[1] - 25).toBeCloseTo(0.89, 1)
    // the default quarter is unchanged
    expect(presetPath('arc', 200, 80)!.strokePath).toMatch(/^M 100 0 C .* 200 40$/)
  })

  it('arc with equal adjust angles runs all the way round', () => {
    const d = presetPath('arc', 200, 80, { adj1: 5400000, adj2: 5400000 })!.strokePath!
    expect(d.match(/C /g)).toHaveLength(4)
    expect(d).toMatch(/^M 100 80 C /)
    expect(d).toMatch(/ 100 80$/)
  })

  it('mathEqual is two horizontal bars centered on the box', () => {
    const r = presetPath('mathEqual', 200, 100)!
    expect(r.path!.match(/M /g)!.length).toBe(2)
    expect(r.path!.match(/Z/g)!.length).toBe(2)
    // bars span hc±36.745%w, thickness 23.52%h, half-gap 5.88%h
    expect(r.path).toMatch(/^M 26.51 20.6 L 173.49 20.6 L 173.49 44.12 L 26.51 44.12 Z/)
    expect(r.path).toMatch(/M 26.51 55.88 L 173.49 55.88 L 173.49 79.4 L 26.51 79.4 Z$/)
  })

  it('funnel has mouth ring hole + body reaching the stem bottom', () => {
    const r = presetPath('funnel', 100, 100)!
    expect(r.path!.match(/M /g)!.length).toBe(2)
    const v = nums(r.path!)
    const ys = v.filter((_, i) => i % 2 === 1)
    expect(Math.max(...ys)).toBeGreaterThan(95) // stem bottom arc reaches ~h
    expect(Math.min(...ys)).toBeLessThanOrEqual(0.01) // mouth top arc reaches y=0
    inBox(r.path!, 100, 100)
    expect(presetPolygon('funnel', 100, 100)).toBeNull()
  })

  it('donut has two subpaths (outer + reversed hole)', () => {
    const r = presetPath('donut', 100, 100)!
    expect(r.path!.match(/M /g)!.length).toBe(2)
    inBox(r.path!, 100, 100)
  })

  it('brackets/braces are stroke-only', () => {
    for (const p of ['leftBracket', 'rightBracket', 'leftBrace', 'rightBrace']) {
      const r = presetPath(p, 40, 120)!
      expect(r.path, p).toBeUndefined()
      expect(r.strokePath, p).toMatch(/^M /)
      inBox(r.strokePath!, 40, 120)
    }
  })

  it('cube/can/bevel/foldedCorner carry decorative strokePath', () => {
    for (const p of [
      'cube',
      'can',
      'bevel',
      'foldedCorner',
      'smileyFace',
      'flowChartPredefinedProcess',
    ]) {
      const r = presetPath(p, 120, 90)!
      expect(r.path, p).toMatch(/^M /)
      expect(r.strokePath, p).toMatch(/^M /)
      inBox(r.path!, 120, 90)
    }
  })

  it('curved/blob presets stay near box', () => {
    for (const p of [
      'heart',
      'moon',
      'sun',
      'cloud',
      'teardrop',
      'plaque',
      'noSmoking',
      'ribbon',
      'ribbon2',
      'wave',
      'doubleWave',
      'uturnArrow',
      'curvedRightArrow',
      'stripedRightArrow',
      'chord',
      'blockArc',
      'frame',
      'round1Rect',
      'round2SameRect',
      'round2DiagRect',
      'snipRoundRect',
      'flowChartDocument',
      'flowChartMultidocument',
      'flowChartConnector',
      'flowChartOr',
      'flowChartSummingJunction',
      'flowChartSort',
      'flowChartDelay',
      'flowChartDisplay',
      'flowChartPunchedTape',
      'flowChartMagneticDisk',
      'flowChartMagneticDrum',
      'flowChartInternalStorage',
    ]) {
      const r = presetPath(p, 120, 90)
      expect(r, p).toBeTruthy()
      const d = r!.path ?? r!.strokePath!
      expect(d, p).toMatch(/^M /)
      inBox(d, 120, 90)
    }
  })

  it('callout paths include tail toward tip', () => {
    for (const p of ['wedgeRoundRectCallout', 'wedgeEllipseCallout', 'cloudCallout']) {
      const r = presetPath(p, 100, 100)!
      expect(r.path, p).toMatch(/^M /)
      // Default tip is below the box → some point has y>h
      expect(Math.max(...nums(r.path!).filter((_, i) => i % 2 === 1)), p).toBeGreaterThan(100)
    }
  })

  it('callout tips are not pinned: a tail longer than twice the box is drawn to its tip (genoffice#3520)', () => {
    const adjust = { adj1: 450000, adj2: -730000 }
    const tip = [50 + 450, 50 - 730]
    expect(presetPolygon('wedgeRectCallout', 100, 100, adjust)).toEqual(expect.arrayContaining(tip))
    for (const p of ['wedgeRoundRectCallout', 'wedgeEllipseCallout']) {
      const v = nums(presetPath(p, 100, 100, adjust)!.path!)
      expect(Math.max(...v.filter((_, i) => i % 2 === 0)), p).toBeCloseTo(tip[0]!, 6)
      expect(Math.min(...v.filter((_, i) => i % 2 === 1)), p).toBeCloseTo(tip[1]!, 6)
    }
    const near = nums(presetPath('cloudCallout', 100, 100, { adj1: 200000, adj2: 0 })!.path!)
    const far = nums(presetPath('cloudCallout', 100, 100, { adj1: 450000, adj2: 0 })!.path!)
    expect(Math.max(...far)).toBeGreaterThan(Math.max(...near) + 200)
  })

  it('smileyFace mouth stays within its pin for out-of-range adj', () => {
    const mouth = (adj: number) => presetPath('smileyFace', 100, 100, { adj })!.strokePath!
    expect(mouth(900000)).toBe(mouth(7000))
    expect(mouth(-900000)).toBe(mouth(-6750))
  })

  it('blockArc respects inner radius adj3', () => {
    const r = presetPath('blockArc', 100, 100, { adj1: 10800000, adj2: 0, adj3: 50000 })!
    const v = nums(r.path!)
    // inner arc radius = 50-50 = 0 → all points converge within the centerline
    for (let i = 0; i < v.length; i += 2) expect(v[i + 1]!).toBeLessThanOrEqual(50.01)
  })

  it('unknown presets return null', () => {
    expect(presetPath('rect', 100, 100)).toBeNull()
    expect(presetPath('ellipse', 100, 100)).toBeNull()
    expect(presetPath(undefined, 100, 100)).toBeNull()
  })
})

describe('circularArrow presets', () => {
  it('returns a ring-with-arrowhead path instead of falling back to a filled rect', () => {
    for (const preset of ['circularArrow', 'leftCircularArrow']) {
      const r = presetPath(preset, 100, 100)
      expect(r?.path).toBeTruthy()
      // annular: two arc sweeps of cubic segments (≥2 each at the default 161° sweep),
      // not a 4-corner box (which would have none)
      expect((r!.path!.match(/C /g) ?? []).length).toBeGreaterThanOrEqual(4)
    }
  })
})

describe('gear9', () => {
  it('returns a 36-point toothed polygon, not a rect fallback', () => {
    const pts = presetPolygon('gear9', 100, 100)
    expect(pts).toBeTruthy()
    expect(pts!.length).toBe(9 * 4 * 2)
  })
})

describe('arrow callouts (tdf150789 SmartArt section arrows)', () => {
  it('upArrowCallout outlines a bottom box with a centered up arrow', () => {
    const pts = presetPolygon('upArrowCallout', 200, 100)!
    expect(pts).toHaveLength(22)
    // Arrow tip at top center
    expect(pts[8]).toBe(100)
    expect(pts[9]).toBe(0)
    // Callout box top at h - h*0.64977 (default adj4)
    expect(pts[1]).toBeCloseTo(100 - 64.977, 1)
    // Box spans the full width at the bottom
    expect(pts.slice(-4)).toEqual([200, 100, 0, 100])
  })

  it('downArrowCallout mirrors vertically (box on top, arrow tip at bottom center)', () => {
    const pts = presetPolygon('downArrowCallout', 200, 100)!
    expect(pts[8]).toBe(100)
    expect(pts[9]).toBe(100)
    expect(pts[1]).toBeCloseTo(64.977, 1)
  })

  it('rightArrowCallout points right with the box on the left', () => {
    const pts = presetPolygon('rightArrowCallout', 100, 200)!
    expect(pts[8]).toBe(100)
    expect(pts[9]).toBe(100)
  })
})

describe('swooshArrow (prod SmartArt rising-arrow diagrams)', () => {
  it('returns a curved arrow path, not a rect fallback', () => {
    const r = presetPath('swooshArrow', 788, 358, { adj1: 25000, adj2: 25000 })
    expect(r).toBeTruthy()
    // Body sweep = two quad beziers; arrowhead = straight segments
    expect((r!.path!.match(/Q /g) ?? []).length).toBe(2)
    // Starts at bottom-left corner
    expect(r!.path!.startsWith('M 0 358')).toBe(true)
    // Arrowhead tip on the right edge, in the upper part (yD = yE/2 + h/20)
    expect(r!.path).toContain('L 788 ')
  })

  it('clamps adj2 to maxAdj2 = 70000*w/ss', () => {
    const r = presetPath('swooshArrow', 100, 100, { adj1: 25000, adj2: 999999 })
    // ad2 capped at 70% of ss → xB = w - 70
    expect(r!.path).toContain('Q 16.67 33.33 30 12.5')
  })
})
