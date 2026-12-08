/** Each bevel preset has its own cross-section: what the straight-on bands and the tilted silhouette show of it. */
import { describe, expect, it } from 'vitest'
import type { Slide } from '@genoffice/pptx-engine'
import { buildRenderSlide } from '../src/build-slide'
import { buildExtrusion, extrusionFrontFace } from '../src/scene3d'
import type { ShapeRenderNode } from '../src/render-tree'

const SIZE = { cx: 12192000, cy: 6858000 }
// the widths and heights PowerPoint's Bevel gallery writes
const GALLERY: Record<string, [number, number]> = {
  circle: [76200, 76200],
  relaxedInset: [76200, 76200],
  cross: [139700, 76200],
  coolSlant: [165100, 76200],
  angle: [76200, 76200],
  softRound: [152400, 50800],
  convex: [76200, 76200],
  slope: [76200, 76200],
  divot: [139700, 139700],
  riblet: [101600, 76200],
  hardEdge: [114300, 76200],
  artDeco: [114300, 76200],
}
const shapeOf = (preset: string, camera: string) => {
  const [wEmu, hEmu] = GALLERY[preset]!
  const el = {
    type: 'text',
    id: 's1',
    name: 'Shape',
    presetGeometry: 'rect',
    transform: {
      offset: { x: 4267200, y: 2057400, cx: 3657600, cy: 2743200 },
      rot: 0,
      flipH: false,
      flipV: false,
    },
    fill: { type: 'solid', color: '#4472C4' },
    text: { paragraphs: [] },
    scene3d: {
      cameraPreset: camera,
      lightRig: 'threePt',
      lightDir: 't',
      bevelTop: { wEmu, hEmu, preset },
    },
  }
  const slide = { elements: [el], decorations: [] } as unknown as Slide
  return buildRenderSlide(slide, SIZE, { fitWidthPx: 1920 }).nodes[0] as ShapeRenderNode
}
const W = 576
const H = 432
const points = (path: string) => (path.match(/-?\d+(\.\d+)?/g) ?? []).map(Number)
const lum = (c: string) =>
  0.299 * parseInt(c.slice(1, 3), 16) +
  0.587 * parseInt(c.slice(3, 5), 16) +
  0.114 * parseInt(c.slice(5, 7), 16)

/** Brightness of the bands of one edge against the face, from the outline in */
function bands(preset: string, edge: 'top' | 'bottom' | 'left' | 'right'): number[] {
  const faces = shapeOf(preset, 'orthographicFront').extrusion!.faces
  const face = lum(faces.at(-1)!.color)
  const out: Array<[number, number]> = []
  for (const f of faces.slice(0, -1)) {
    const p = points(f.path)
    const xs = p.filter((_, i) => i % 2 === 0)
    const ys = p.filter((_, i) => i % 2 === 1)
    const cx = xs.reduce((a, b) => a + b) / xs.length
    const cy = ys.reduce((a, b) => a + b) / ys.length
    const across = edge === 'top' || edge === 'bottom'
    if (Math.abs(across ? cx - W / 2 : cy - H / 2) > 40) continue
    const depth = { top: cy, bottom: H - cy, left: cx, right: W - cx }[edge]
    if (depth < 40) out.push([depth, lum(f.color) / face])
  }
  return out.sort((a, b) => a[0] - b[0]).map((b) => b[1])
}

function silhouette(preset: string) {
  const ys = shapeOf(preset, 'isometricTopUp')
    .extrusion!.faces.flatMap((f) => points(f.path))
    .filter((_, i) => i % 2 === 1)
  return { top: Math.min(...ys), bottom: Math.max(...ys) }
}

describe('bevel presets, straight on', () => {
  it('every preset draws bands of its own', () => {
    const seen = new Set(
      Object.keys(GALLERY).map((p) =>
        bands(p, 'right')
          .map((v) => v.toFixed(2))
          .join(),
      ),
    )
    expect(seen.size).toBe(12)
  })

  it('relaxedInset: a lit rim, then the fall to a face set down inside it', () => {
    const top = bands('relaxedInset', 'top')
    const crest = top.indexOf(Math.max(...top))
    expect(top[crest]).toBeGreaterThan(1.2)
    expect(Math.min(...top.slice(crest + 1))).toBeLessThan(0.7)
    // the fall faces the light on the bottom edge
    const bottom = bands('relaxedInset', 'bottom')
    expect(Math.max(...bottom.slice(bottom.length / 2))).toBeGreaterThan(1.2)
  })

  it('softRound: past the rim the surface dips, dark at the top edge and lit at the bottom one', () => {
    const top = bands('softRound', 'top').slice(3, -2)
    const bottom = bands('softRound', 'bottom').slice(3, -2)
    for (const v of top) expect(v).toBeLessThan(1)
    for (const v of bottom) expect(v).toBeGreaterThan(1.1)
  })

  it('slope and hardEdge: a level rim between the wall and the fall', () => {
    for (const preset of ['slope', 'hardEdge']) {
      const right = bands(preset, 'right')
      expect(right[0]).toBeLessThan(0.5)
      expect(right.filter((v) => Math.abs(v - 1) < 0.01).length).toBeGreaterThanOrEqual(1)
    }
    // the inner side of the slope rim is its darkest band on the left edge
    expect(Math.min(...bands('slope', 'left').slice(4))).toBeLessThan(0.3)
  })

  it('convex steepens on its way in; coolSlant is a chamfer that rounds over', () => {
    const convex = bands('convex', 'right')
    expect(convex[0]).toBeGreaterThan(0.9)
    expect(convex.at(-2)).toBeLessThan(0.5)
    const slant = bands('coolSlant', 'right')
    expect(slant[0]).toBeLessThan(0.6)
    for (let i = 1; i < slant.length; i++)
      expect(slant[i]).toBeGreaterThanOrEqual(slant[i - 1]! - 0.01)
  })
})

describe('bevel presets under a camera', () => {
  // seen from above, 12 px of height is 9.8 px down the screen
  const UNIT = 12 * Math.cos(Math.asin(1 / Math.sqrt(3)))
  const angle = silhouette('angle')

  it('the outline sits the bevel height behind the shape, whatever the preset', () => {
    for (const preset of Object.keys(GALLERY)) {
      const drop = (silhouette(preset).bottom - angle.bottom) / UNIT
      expect(drop).toBeCloseTo((GALLERY[preset]![1] - 76200) / 76200, 1)
    }
  })

  it('a wall at the outline stands over the far corner, a chamfer does not', () => {
    // PowerPoint: 6 to 7 px over the angle bevel's corner at this size
    for (const preset of ['relaxedInset', 'slope', 'hardEdge'])
      expect(angle.top - silhouette(preset).top).toBeGreaterThan(4)
    for (const preset of ['cross', 'convex', 'artDeco'])
      expect(Math.abs(angle.top - silhouette(preset).top)).toBeLessThan(2)
  })

  it('a rim that stands higher than the face is drawn after it', () => {
    const fills = (preset: string) =>
      shapeOf(preset, 'isometricTopUp').extrusion!.faces.filter((f) => !f.stroke)
    const area = (path: string) => {
      const p = points(path)
      let a = 0
      for (let i = 0; i < p.length; i += 2) {
        const j = (i + 2) % p.length
        a += p[i]! * p[j + 1]! - p[j]! * p[i + 1]!
      }
      return Math.abs(a) / 2
    }
    // the first fill lies under the strips; of the rest the cap is the one large face
    const capAt = (preset: string) => {
      const areas = fills(preset)
        .slice(1)
        .map((f) => area(f.path))
      return { cap: areas.indexOf(Math.max(...areas)), count: areas.length }
    }
    const angleCap = capAt('angle')
    expect(angleCap.cap).toBe(angleCap.count - 1)
    for (const preset of ['relaxedInset', 'slope', 'hardEdge', 'softRound']) {
      const at = capAt(preset)
      expect(at.cap).toBeLessThan(at.count - 1)
      // the shadow is still cast in the face's colour
      const faces = shapeOf(preset, 'isometricTopUp').extrusion!.faces
      expect(extrusionFrontFace(faces)).toBe(faces.filter((f) => !f.stroke && !f.over).at(-1))
      expect(faces.some((f) => f.over)).toBe(true)
    }
  })
})

describe('what lies under the strips of a tilted bevel', () => {
  const build = (frontUsesFill: boolean) =>
    buildExtrusion({
      rings: [[0, 0, W, 0, W, H, 0, H]],
      w: W,
      h: H,
      depthPx: 0,
      zPx: 0,
      scene: { cameraPreset: 'isometricTopUp', lightRig: 'threePt', lightDir: 't' } as never,
      frontColor: '#4472C4',
      sideColor: '#4472C4',
      bevel: { wPx: 12, hPx: 12, preset: 'angle' },
      ...(frontUsesFill ? { frontUsesFill } : {}),
    })!.faces

  it('a solid front: its colour over the whole outline; a front with a fill of its own: nothing', () => {
    const solid = build(false)
    const own = build(true)
    expect(solid.length).toBe(own.length + 1)
    expect(own.filter((f) => f.front)).toHaveLength(1)
    // every face under a gradient or picture front is a strip or the front itself
    expect(own.map((f) => f.path)).toEqual(solid.slice(1).map((f) => f.path))
  })
})

describe('the light on a bevel seen under isometricTopUp', () => {
  const strips = (preset: string, hPx = 40) => {
    const faces = buildExtrusion({
      rings: [[0, 0, W, 0, W, H, 0, H]],
      w: W,
      h: H,
      depthPx: 0,
      zPx: 0,
      scene: { cameraPreset: 'isometricTopUp', lightRig: 'threePt', lightDir: 't' } as never,
      frontColor: '#4472C4',
      sideColor: '#4472C4',
      bevel: { wPx: 40, hPx, preset },
    })!.faces
    const face = lum(extrusionFrontFace(faces)!.color)
    // the first face is the face's colour laid under the strips
    return faces
      .slice(1)
      .filter((f) => f !== extrusionFrontFace(faces))
      .map((f) => lum(f.color) / face)
  }

  it('a 45 degree chamfer: the bottom edge turns the key light to the eye, the left one is dark', () => {
    const [left, bottom] = strips('angle').sort((x, y) => x - y)
    expect(strips('angle')).toHaveLength(2)
    expect(left).toBeGreaterThan(0.45)
    expect(left).toBeLessThan(0.7)
    // PowerPoint: 1.28
    expect(bottom).toBeGreaterThan(1.1)
    expect(bottom).toBeLessThan(1.35)
  })

  it('a steep chamfer facing the eye is darker than the face on both edges', () => {
    const [left, bottom] = strips('angle', 120).sort((x, y) => x - y)
    // PowerPoint: 0.54 and 0.73 to 0.9
    expect(left).toBeGreaterThan(0.45)
    expect(left).toBeLessThan(0.65)
    expect(bottom).toBeGreaterThan(0.7)
    expect(bottom).toBeLessThan(1)
  })

  it.each(['relaxedInset', 'softRound', 'slope', 'hardEdge', 'coolSlant'])(
    '%s: the steep strips at the outline carry no highlight, the turn of a rim does',
    (preset) => {
      const all = strips(preset)
      expect(Math.max(...all)).toBeGreaterThan(1.15)
      expect(Math.min(...all)).toBeGreaterThan(0.4)
      expect(all.filter((v) => v > 1.15).length).toBeLessThan(all.length / 2)
    },
  )
})

describe('a bottom bevel seen straight from behind', () => {
  const peak = (lon: number) => {
    const faces = buildExtrusion({
      rings: [[0, 0, W, 0, W, H, 0, H]],
      w: W,
      h: H,
      depthPx: 20,
      zPx: 0,
      scene: {
        cameraPreset: 'orthographicFront',
        cameraRot: { lat: 0, lon: lon * 60000, rev: 0 },
        lightRig: 'threePt',
        lightDir: 't',
      } as never,
      frontColor: '#4472C4',
      sideColor: '#4472C4',
      bevelBottom: { wPx: 40, hPx: 40, preset: 'circle' },
    })!.faces
    return Math.max(...faces.map((f) => lum(f.color)))
  }

  it('is lit by the one rule of every view: nothing jumps as the camera comes round to it', () => {
    expect(Math.abs(peak(180) - peak(179.9))).toBeLessThan(1)
  })
})
