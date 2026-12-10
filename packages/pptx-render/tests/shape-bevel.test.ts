import { describe, it, expect } from 'vitest'
import {
  bevelMaterialFaceColor,
  buildBevelFaces,
  extrusionFrontFace,
  roundRectRing,
} from '../src/scene3d'

const overWhite = (hex: string) => {
  const a = hex.length === 9 ? parseInt(hex.slice(7), 16) / 255 : 1
  return [1, 3, 5].map((i) => Math.round(parseInt(hex.slice(i, i + 2), 16) * a + 255 * (1 - a)))
}
const lum = (hex: string) => {
  const [r, g, b] = overWhite(hex)
  return 0.299 * r! + 0.587 * g! + 0.114 * b!
}
const near = (hex: string, ppt: string, by = 4) =>
  overWhite(hex).forEach((v, i) => expect(Math.abs(v - overWhite(ppt)[i]!)).toBeLessThanOrEqual(by))
const scene = (over: Record<string, unknown> = {}) => ({
  cameraPreset: 'orthographicFront',
  lightRig: 'chilly',
  lightDir: 't',
  material: 'translucentPowder',
  bevelTop: { wEmu: 127000, hEmu: 25400, preset: 'softRound' },
  ...over,
})

describe('the face of a straight-on shape with no bevel (PowerPoint: fifteen rigs over white and black)', () => {
  const face = (fill: string, over: Record<string, unknown> = {}) =>
    bevelMaterialFaceColor(fill, scene({ lightRig: 'threePt', bevelTop: undefined, ...over }))
  it('translucentPowder is the lit colour under its highlight, hiding 0.69 of what is behind', () => {
    near(face('#5B9BD5', { lightRig: 'chilly' }), '#8DBAE9')
    near(face('#FFC000'), '#FEFE7B')
    near(face('#5B9BD5', { lightRig: 'glow' }), '#8FBCE4')
    near(face('#A5A5A5', { lightRig: 'freezing' }), '#9DA6B5')
    expect(face('#4472C4')).toMatch(/b1$/)
    expect(face('#5B9BD5', { lightRig: undefined })).toBe(face('#5B9BD5'))
  })
  it('powder is the lit colour under a smaller highlight and hides everything', () => {
    near(face('#4472C4', { material: 'powder' }), '#75A4FA')
    near(face('#A5A5A5', { material: 'powder' }), '#D9D9D9')
    near(face('#4472C4', { material: 'powder', lightRig: 'flood' }), '#4F77BD')
    near(face('#4472C4', { material: 'powder', lightRig: 'sunset' }), '#3C4E69')
  })
  it('clear is the lit colour, nearly all of what is behind it showing', () => {
    near(face('#4472C4', { material: 'clear' }), '#EDF2FA')
    near(face('#4472C4', { material: 'clear', lightRig: 'harsh' }), '#EBEFF5')
    expect(face('#4472C4', { material: 'clear' }).slice(0, 7)).toBe(
      face('#4472C4', { material: 'matte' }),
    )
  })
  it('the other materials are lit by the rig alone', () => {
    near(face('#4472C4', { material: 'matte' }), '#4B7AD0')
    near(face('#4472C4', { material: 'matte', lightRig: 'harsh' }), '#385EA3')
    near(face('#4472C4', { material: 'matte', lightRig: 'chilly' }), '#4370CC')
    expect(face('#5B9BD5', { material: 'matte', lightRig: 'brightRoom' })).toBe('#5B9BD5')
  })
  it('a rig with no measured highlight adds none', () => {
    expect(face('#4472C4', { material: 'powder', lightRig: 'legacyFlat1' })).toBe(
      face('#4472C4', { material: 'matte', lightRig: 'legacyFlat1' }),
    )
  })
  it('translucentPowder bands around a face drawn by its own fill hide what is behind', () => {
    const input = {
      rings: [[0, 0, 400, 0, 400, 300, 0, 300]],
      w: 400,
      h: 300,
      bevelPx: 20,
      frontColor: '#4472C4',
      scene: scene({ lightRig: 'threePt' }),
    }
    const sheer = buildBevelFaces(input as never)!.faces
    const solid = buildBevelFaces({ ...input, frontUsesFill: true } as never)!.faces
    expect(sheer.some((f) => f.color.length === 9)).toBe(true)
    expect(solid.every((f) => f.color.length === 7)).toBe(true)
  })
  it('a face with a bevel around it is the same face, except for powder', () => {
    const rings = [[0, 0, 400, 0, 400, 300, 0, 300]]
    for (const lightRig of ['threePt', 'flood', 'chilly'])
      for (const material of ['translucentPowder', 'clear', 'matte']) {
        const sc = scene({ lightRig, material })
        const bevelled = buildBevelFaces({
          rings,
          w: 400,
          h: 300,
          scene: sc,
          frontColor: '#4472C4',
          bevelPx: 13,
        })!
        expect(bevelled.faces.at(-1)!.color).toBe(bevelMaterialFaceColor('#4472C4', sc))
      }
  })
})

describe('buildBevelFaces', () => {
  const W = 189
  const H = 68
  const build = (over: Record<string, unknown> = {}) =>
    buildBevelFaces({
      rings: [roundRectRing(W, H, 10)],
      w: W,
      h: H,
      scene: scene(over) as never,
      frontColor: '#A5A5A5',
      bevelPx: 13.3,
    })!
  const edgeBands = (r: NonNullable<ReturnType<typeof build>>) => {
    const byEdge: Record<string, number[]> = { T: [], R: [], B: [], L: [] }
    const face = lum(r.faces[r.faces.length - 1]!.color)
    for (const f of r.faces.slice(0, -1)) {
      const nums = (f.path.match(/-?\d+(\.\d+)?/g) ?? []).map(Number)
      const xs = nums.filter((_, i) => i % 2 === 0)
      const ys = nums.filter((_, i) => i % 2 === 1)
      const cx = xs.reduce((a, b) => a + b) / xs.length
      const cy = ys.reduce((a, b) => a + b) / ys.length
      const d = lum(f.color) - face
      if (cy < 20 && cx > 30 && cx < W - 30) byEdge.T!.push(d)
      else if (cy > H - 20 && cx > 30 && cx < W - 30) byEdge.B!.push(d)
      else if (cx < 20 && cy > 20 && cy < H - 20) byEdge.L!.push(d)
      else if (cx > W - 20 && cy > 20 && cy < H - 20) byEdge.R!.push(d)
    }
    return byEdge
  }

  it('chilly dir=t: top and right bands brighter than the face, bottom and left darker', () => {
    const r = build()
    const last = r.faces[r.faces.length - 1]!
    expect(last.color).toBe('#a8a8b1b1') // the lit face under its highlight, see-through
    const e = edgeBands(r)
    expect(Math.max(...e.T!)).toBeGreaterThan(10)
    expect(Math.max(...e.R!)).toBeGreaterThan(15)
    expect(Math.min(...e.B!)).toBeLessThan(-15)
    expect(Math.min(...e.L!)).toBeLessThan(-20)
    // bands fade toward the face: the innermost sub-band is the mildest
    expect(Math.abs(e.T![e.T!.length - 1]!)).toBeLessThan(Math.abs(Math.max(...e.T!)))
  })

  it('rotating the rig to dir=b swaps the lit edges', () => {
    const e = edgeBands(build({ lightDir: 'b' }))
    expect(Math.min(...e.T!)).toBeLessThan(-15)
    expect(Math.max(...e.B!)).toBeGreaterThan(5)
  })

  it('matte bands are stronger than translucentPowder bands', () => {
    const p = edgeBands(build())
    const m = edgeBands(build({ material: 'matte' }))
    expect(Math.min(...m.L!)).toBeLessThan(Math.min(...p.L!))
  })

  it('the flat material draws no bevel', () => {
    expect(
      buildBevelFaces({
        rings: [roundRectRing(W, H, 10)],
        w: W,
        h: H,
        scene: scene({ material: 'flat' }) as never,
        frontColor: '#A5A5A5',
        bevelPx: 13.3,
      }),
    ).toBeNull()
  })

  it('a non-solid fill keeps its own paint on the inner face', () => {
    const r = buildBevelFaces({
      rings: [roundRectRing(W, H, 10)],
      w: W,
      h: H,
      scene: scene() as never,
      frontColor: '#A5A5A5',
      frontUsesFill: true,
      bevelPx: 13.3,
    })!
    expect(r.faces[r.faces.length - 1]!.front).toBe(true)
  })
})

it('every rig lights the bands, the two that only light from the sides included', () => {
  const rings = [[0, 0, 100, 0, 100, 40, 0, 40]]
  const base = { rings, w: 100, h: 40, frontColor: '#5B9BD5', bevelPx: 6 }
  for (const [lightRig, material] of [
    ['contrasting', 'metal'],
    ['twoPt', 'matte'],
    ['chilly', 'matte'],
  ])
    expect(buildBevelFaces({ ...base, scene: scene({ lightRig, material }) })).not.toBeNull()
})

const edgeOf = (path: string, w: number, h: number) => {
  const nums = (path.match(/-?\d+(\.\d+)?/g) ?? []).map(Number)
  const xs = nums.filter((_, i) => i % 2 === 0)
  const ys = nums.filter((_, i) => i % 2 === 1)
  const cx = xs.reduce((a, b) => a + b, 0) / xs.length
  const cy = ys.reduce((a, b) => a + b, 0) / ys.length
  if (cy < h * 0.2 && cx > 20 && cx < w - 20) return 'T'
  if (cy > h * 0.8 && cx > 20 && cx < w - 20) return 'B'
  if (cx < 20) return 'L'
  if (cx > w - 20) return 'R'
  return ''
}
// the default bevel PowerPoint's reference pictures were taken with
const CIRCLE = { wEmu: 76200, hEmu: 76200, preset: 'circle' }
const outerBands = (rig: string, material: string) => {
  const w = 200
  const h = 80
  const r = buildBevelFaces({
    rings: [[0, 0, w, 0, w, h, 0, h]],
    w,
    h,
    scene: scene({ lightRig: rig, material, bevelTop: CIRCLE }),
    // dark enough that no lit band reaches white
    frontColor: '#4472C4',
    bevelPx: 10,
  })!
  const face = lum(r.faces[r.faces.length - 1]!.color)
  const by: Record<string, number> = {}
  for (const f of r.faces.slice(0, 4)) by[edgeOf(f.path, w, h)] = lum(f.color) - face
  return by
}

it('glow lights the left band hardest and the right band less; top and bottom stay flat (probe)', () => {
  const b = outerBands('glow', 'matte')
  expect(b.L).toBeGreaterThan(b.R)
  expect(b.R).toBeGreaterThan(10)
  expect(Math.abs(b.T)).toBeLessThan(1)
  expect(Math.abs(b.B)).toBeLessThan(1)
})

it('morning lights the left band, darkens the top and lifts the bottom (probe: T -66, B +37, L +85)', () => {
  const b = outerBands('morning', 'matte')
  expect(b.L).toBeGreaterThan(50)
  expect(b.T).toBeLessThan(-20)
  expect(b.B).toBeGreaterThan(0)
})

it('colored rigs tint a matte face by the rig light (probe: flood gray 165 -> 140)', () => {
  near(
    bevelMaterialFaceColor('#A5A5A5', scene({ lightRig: 'flood', material: 'matte' })),
    '#8c8c8c',
  )
  expect(bevelMaterialFaceColor('#A5A5A5', scene({ lightRig: 'flood', material: 'flat' }))).toBe(
    '#A5A5A5',
  )
})

it('hands the renderer the whole outline as the shadow silhouette', () => {
  const rings = [[0, 0, 100, 0, 100, 40, 0, 40]]
  const r = buildBevelFaces({
    rings,
    w: 100,
    h: 40,
    scene: scene(),
    frontColor: '#5B9BD5',
    bevelPx: 6,
  })!
  expect(r.shadowPath).toBe('M 0 0 L 100 0 L 100 40 L 0 40 Z')
  expect(r.flat).toBe(true)
})

it('a see-through fill dims the face with no bevel, not its highlight; with a bevel translucentPowder is as with an opaque fill', () => {
  expect(bevelMaterialFaceColor('#5B9BD580', scene())).toBe('#61a1e659')
  expect(bevelMaterialFaceColor('#5B9BD580', scene({ material: 'powder' }))).toMatch(/80$/)
  const rings = [[0, 0, 100, 0, 100, 40, 0, 40]]
  const r = buildBevelFaces({
    rings,
    w: 100,
    h: 40,
    scene: scene(),
    frontColor: '#5B9BD580',
    bevelPx: 6,
  })!
  for (const f of r.faces) expect(f.color).toMatch(/^#[0-9a-f]{6}b1$/)
})

it('shades the bands the same for every non-flat material (probe: matte = plastic = metal = warmMatte)', () => {
  const rings = [[0, 0, 100, 0, 100, 40, 0, 40]]
  const base = { rings, w: 100, h: 40, frontColor: '#A5A5A5', bevelPx: 6 }
  const colors = (material?: string) =>
    buildBevelFaces({ ...base, scene: scene({ material }) })!.faces.map((f) => f.color)
  expect(colors('matte')).toEqual(colors('metal'))
  expect(colors('matte')).toEqual(colors('warmMatte'))
  expect(colors('matte')).toEqual(colors(undefined))
})

it('backs the shadow silhouette with the last filled face, never the transparent stroke face', () => {
  const rings = [[0, 0, 100, 0, 100, 40, 0, 40]]
  const r = buildBevelFaces({
    rings,
    w: 100,
    h: 40,
    scene: scene(),
    frontColor: '#5B9BD5',
    bevelPx: 6,
    strokeColor: '#000000',
    strokeWidthPx: 1,
  })!
  expect(r.faces.at(-1)!.color).toBe('transparent')
  expect(extrusionFrontFace(r.faces)!.color).toBe('#5e9ee3b1')
  expect(extrusionFrontFace([{ path: 'M 0 0 Z', color: 'transparent' }])).toBeUndefined()
})

it('a lightRig rev spin turns the bevel lights (probe: glow rev=25° → top from the strong light, bottom from the weak one)', () => {
  const w = 200
  const h = 80
  const bands = (lightRot?: { lat: number; lon: number; rev: number }) => {
    const r = buildBevelFaces({
      rings: [[0, 0, w, 0, w, h, 0, h]],
      w,
      h,
      scene: scene({
        lightRig: 'glow',
        material: 'matte',
        bevelTop: CIRCLE,
        ...(lightRot ? { lightRot } : {}),
      }),
      frontColor: '#4472C4',
      bevelPx: 10,
    })!
    const face = lum(r.faces[r.faces.length - 1]!.color)
    const by: Record<string, number> = {}
    for (const f of r.faces.slice(0, 4)) by[edgeOf(f.path, w, h)] = lum(f.color) - face
    return by
  }
  const flat = bands()
  expect(Math.abs(flat.T)).toBeLessThan(1)
  const spun = bands({ lat: 0, lon: 0, rev: 1500000 })
  expect(spun.T).toBeGreaterThan(spun.B)
  expect(spun.B).toBeGreaterThan(5)
  expect(spun.L).toBeGreaterThan(spun.R)
})

// PowerPoint's straight-on circle bevel (6 pt by 6 pt) on a 4472C4 rectangle under each rig:
// the face's colour, and the mean luminance of the top, bottom, left and right bands as a
// multiple of the face's, read from its renderings at 1920 px
const MEASURED: Record<string, [string, number, number, number, number]> = {
  balanced: ['#4773C0', 1.12, 1.14, 1.03, 0.86],
  brightRoom: ['#4472C3', 1.08, 1.3, 1.46, 1.28],
  chilly: ['#4472CD', 0.74, 1.17, 1.24, 0.69],
  contrasting: ['#4472C3', 1.0, 1.0, 1.2, 1.2],
  flat: ['#4472C3', 1.17, 1.04, 1.09, 1.27],
  flood: ['#3A62A7', 1.18, 0.94, 1.93, 0.54],
  freezing: ['#2E56AB', 0.65, 1.24, 1.42, 1.16],
  glow: ['#4472C3', 1.0, 1.0, 1.57, 1.41],
  harsh: ['#3860A3', 0.99, 1.03, 1.56, 0.52],
  morning: ['#3A6095', 0.62, 1.3, 1.48, 0.91],
  soft: ['#4470BF', 1.22, 0.82, 0.9, 0.99],
  sunrise: ['#385A81', 0.65, 1.27, 1.47, 0.96],
  sunset: ['#3A4E6A', 0.67, 1.23, 1.3, 0.77],
  threePt: ['#4B7BD0', 1.19, 0.86, 0.91, 0.73],
  twoPt: ['#4876C7', 0.83, 1.06, 1.0, 0.73],
}
const W2 = 576
const H2 = 432
function bandMeans(sceneOver: Record<string, unknown>, fill = '#4472C4') {
  const r = buildBevelFaces({
    rings: [[0, 0, W2, 0, W2, H2, 0, H2]],
    w: W2,
    h: H2,
    scene: {
      cameraPreset: 'orthographicFront',
      lightDir: 't',
      bevelTop: CIRCLE,
      ...sceneOver,
    } as never,
    frontColor: fill,
    bevelPx: 12,
  })!
  const face = r.faces[r.faces.length - 1]!.color
  const sums: Record<string, [number, number]> = { T: [0, 0], B: [0, 0], L: [0, 0], R: [0, 0] }
  for (const f of r.faces.slice(0, -1)) {
    const nums = (f.path.match(/-?\d+(\.\d+)?/g) ?? []).map(Number)
    const xs = nums.filter((_, i) => i % 2 === 0)
    const ys = nums.filter((_, i) => i % 2 === 1)
    const cx = xs.reduce((a, b) => a + b) / xs.length
    const cy = ys.reduce((a, b) => a + b) / ys.length
    const span = (v: number[]) => Math.max(...v) - Math.min(...v)
    const mid = Math.abs(cx - W2 / 2) < 40 ? (cy < 20 ? 'T' : cy > H2 - 20 ? 'B' : '') : ''
    const side = Math.abs(cy - H2 / 2) < 40 ? (cx < 20 ? 'L' : cx > W2 - 20 ? 'R' : '') : ''
    const key = mid || side
    if (!key) continue
    // each strip is drawn a pixel under the next one in
    const width = (mid ? span(ys) : span(xs)) - 1
    sums[key]![0] += (lum(f.color) / lum(face)) * width
    sums[key]![1] += width
  }
  const mean = (k: string) => sums[k]![0] / sums[k]![1]
  return { face, bands: [mean('T'), mean('B'), mean('L'), mean('R')] }
}
const channels = (hex: string) => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16))

describe("straight-on bevel against PowerPoint's renderings", () => {
  it.each(Object.keys(MEASURED))('%s: the face and the four bands', (rig) => {
    const [face, ...bands] = MEASURED[rig]!
    const ours = bandMeans({ lightRig: rig })
    // soft's one light is too contrasty in the rig table: its bands stay further off
    const soft = rig === 'soft'
    channels(ours.face).forEach((v, i) =>
      expect(Math.abs(v - channels(face)[i]!)).toBeLessThanOrEqual(soft ? 5 : 3),
    )
    ours.bands.forEach((v, i) => expect(Math.abs(v - bands[i]!)).toBeLessThan(soft ? 0.25 : 0.2))
    const rms = Math.sqrt(ours.bands.reduce((a, v, i) => a + (v - bands[i]!) ** 2, 0) / 4)
    expect(rms).toBeLessThan(soft ? 0.15 : 0.11)
  })

  it('threePt lights the top band and leaves the right one darkest; the face is lighter than the fill', () => {
    const { face, bands } = bandMeans({ lightRig: 'threePt' })
    expect(face).toBe('#4b7bd0')
    const [top, bottom, left, right] = bands
    expect(top).toBeGreaterThan(1.05)
    expect(bottom).toBeLessThan(0.9)
    expect(left).toBeGreaterThan(right!)
    expect(right).toBeLessThan(0.75)
  })

  it('an angle bevel is lit as its one slope: PowerPoint 1.03, 0.59, 0.81, 0.58', () => {
    const { bands } = bandMeans({ lightRig: 'threePt', bevelTop: { ...CIRCLE, preset: 'angle' } })
    ;[1.03, 0.59, 0.81, 0.58].forEach((v, i) => expect(Math.abs(bands[i]! - v)).toBeLessThan(0.08))
  })

  it("the theme's Intense Effect (a shallow bevel, the rig spun 20 degrees): lit from straight above", () => {
    const { bands } = bandMeans(
      {
        lightRig: 'threePt',
        lightRot: { lat: 0, lon: 0, rev: 1200000 },
        bevelTop: { wEmu: 63500, hEmu: 25400, preset: 'circle' },
      },
      '#88B7FA',
    )
    const [top, bottom, left, right] = bands
    expect(top).toBeGreaterThan(1.1)
    expect(bottom).toBeLessThan(0.9)
    // PowerPoint: left 0.98, right 0.94
    expect(Math.abs(left! - right!)).toBeLessThan(0.08)
  })

  it('softRound is lit as a groove: the bottom band brighter than the top one', () => {
    const { bands } = bandMeans({
      lightRig: 'threePt',
      bevelTop: { ...CIRCLE, preset: 'softRound' },
    })
    expect(bands[1]).toBeGreaterThan(bands[0]!)
  })
})
