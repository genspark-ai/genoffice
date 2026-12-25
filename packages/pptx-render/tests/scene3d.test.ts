import { describe, it, expect } from 'vitest'
import {
  buildExtrusion,
  inPlaneRotationDeg,
  flattenSvgPath,
  ellipseRing,
  insetRing,
  insetRingWithin,
  roundRectRing,
  type Scene3DProps,
} from '../src/scene3d'

const RECT = [0, 0, 200, 0, 200, 100, 0, 100]

function scene(over: Partial<Scene3DProps> = {}): Scene3DProps {
  return { cameraPreset: 'isometricRightUp', lightRig: 'threePt', lightDir: 't', ...over }
}

function build(over: Partial<Scene3DProps> = {}, extra: Record<string, unknown> = {}) {
  return buildExtrusion({
    rings: [RECT],
    w: 200,
    h: 100,
    depthPx: 40,
    zPx: 0,
    scene: scene(over),
    frontColor: '#C5E0B4',
    sideColor: '#ED7D31',
    ...extra,
  })
}

/** Parse "M x y L …" into [x,y,…] (absolute path emitted by the extrusion builder). */
function pathPoints(d: string): number[] {
  return d
    .split(/[\s,]+/)
    .filter((t) => /^-?[\d.]+$/.test(t))
    .map(Number)
}

function centroid(pts: number[]): { x: number; y: number } {
  let x = 0
  let y = 0
  for (let i = 0; i < pts.length; i += 2) {
    x += pts[i]!
    y += pts[i + 1]!
  }
  return { x: (x * 2) / pts.length, y: (y * 2) / pts.length }
}

describe('flattenSvgPath', () => {
  it('polylines close into rings, curves get sampled', () => {
    const rings = flattenSvgPath('M 0 0 L 10 0 L 10 10 L 0 10 Z')
    expect(rings).toHaveLength(1)
    expect(rings[0]).toEqual([0, 0, 10, 0, 10, 10, 0, 10])
    const curved = flattenSvgPath('M 0 0 C 0 10 10 10 10 0 Z')
    expect(curved[0]!.length).toBeGreaterThan(8)
  })

  it('multiple subpaths become separate rings (donut hole)', () => {
    const rings = flattenSvgPath('M 0 0 L 20 0 L 20 20 L 0 20 Z M 5 5 L 15 5 L 15 15 L 5 15 Z')
    expect(rings).toHaveLength(2)
  })

  it('sanitizes hostile tokens to finite numbers', () => {
    const rings = flattenSvgPath('M NaN Infinity L 1e400 -1e400 C 0 0 0 0 NaN NaN Z')
    for (const ring of rings) {
      expect(ring.length).toBeGreaterThan(0)
      for (const v of ring) expect(Number.isFinite(v)).toBe(true)
    }
    expect(flattenSvgPath('M 0 0 C 0 10 10 10 10 0 Z', 10000)[0]!.length).toBeLessThanOrEqual(
      32 * 2 + 2,
    )
  })
})

describe('ring helpers', () => {
  it('ellipseRing stays on the ellipse', () => {
    const r = ellipseRing(200, 100, 16)
    for (let i = 0; i < r.length; i += 2) {
      const dx = (r[i]! - 100) / 100
      const dy = (r[i + 1]! - 50) / 50
      expect(dx * dx + dy * dy).toBeCloseTo(1, 6)
    }
  })

  it('roundRectRing clamps the radius and keeps corners inside the box', () => {
    const r = roundRectRing(100, 40, 500)
    for (let i = 0; i < r.length; i += 2) {
      expect(r[i]!).toBeGreaterThanOrEqual(-0.001)
      expect(r[i]!).toBeLessThanOrEqual(100.001)
      expect(r[i + 1]!).toBeGreaterThanOrEqual(-0.001)
      expect(r[i + 1]!).toBeLessThanOrEqual(40.001)
    }
  })
})

describe('inPlaneRotationDeg', () => {
  it('orthographicFront + rev-only rot spins the flat shape (opposite orientation)', () => {
    expect(
      inPlaneRotationDeg(
        scene({ cameraPreset: 'orthographicFront', cameraRot: { lat: 0, lon: 0, rev: 5400000 } }),
      ),
    ).toBe(-90)
  })

  it('extrusion, tilted cameras and unknown presets need the mesh path', () => {
    expect(
      inPlaneRotationDeg(
        scene({
          cameraPreset: 'orthographicFront',
          cameraRot: { lat: 0, lon: 0, rev: 5400000 },
          extrusionEmu: 1,
        }),
      ),
    ).toBeNull()
    expect(inPlaneRotationDeg(scene())).toBeNull()
    expect(inPlaneRotationDeg(scene({ cameraPreset: 'nope' }))).toBeNull()
    // a z shift changes perspective scale / oblique offset even without depth
    expect(inPlaneRotationDeg(scene({ cameraPreset: 'perspectiveFront', zEmu: 914400 }))).toBeNull()
  })
})

describe('buildExtrusion', () => {
  it('depth 0 projects just the tilted front cap; unknown cameras bail out', () => {
    const flat = build({}, { depthPx: 0 })!
    expect(flat.faces).toHaveLength(1)
    expect(flat.faces[0]!.color).not.toBe('transparent')
    expect(build({ cameraPreset: 'bogus' })).toBeNull()
  })

  it('isometric rect: back cap, visible walls, then front cap on top (painter order)', () => {
    const ext = build()!
    expect(ext.wireframe).toBeUndefined()
    const front = ext.faces[ext.faces.length - 1]!
    expect(front.color).not.toBe('transparent')
    // threePt lights the face 1.04 times its colour (CEEABC); this camera turns the fill
    // light's glint to the eye, 15 more a channel in PowerPoint
    const channel = (i: number) => parseInt(front.color.slice(i, i + 2), 16)
    ;[0xce, 0xea, 0xbc].forEach((v, k) => {
      expect(channel(1 + k * 2) - v).toBeGreaterThanOrEqual(12)
      expect(channel(1 + k * 2) - v).toBeLessThanOrEqual(18)
    })
    // rect → 2 walls survive culling (left + top), plus the front cap; back cap is hidden
    expect(ext.faces.length).toBeGreaterThanOrEqual(3)
  })

  it('cameras that turn no light to the eye show the cap alike; one that does shows it lighter', () => {
    const cap = (cameraPreset: string) => build({ cameraPreset })!.faces.at(-1)!.color
    const red = (c: string) => parseInt(c.slice(1, 3), 16)
    const plain = cap('isometricLeftDown')
    expect(Math.abs(red(cap('perspectiveContrastingLeftFacing')) - red(plain))).toBeLessThanOrEqual(
      2,
    )
    expect(red(cap('isometricRightUp'))).toBeGreaterThan(red(plain) + 10)
  })

  it('legacy oblique: side walls stay visible and the extrusion offsets along the skew', () => {
    const ext = build({ cameraPreset: 'legacyObliqueTopLeft' })!
    expect(ext.faces.length).toBeGreaterThanOrEqual(3) // ≥2 walls + front cap
    // Wireframe emits both caps: 50% skew at -45° puts the back cap 40·0.5·cos45 ≈ 14.1px
    // left/up of the front cap: the side the camera is named for.
    const wf = build({ cameraPreset: 'legacyObliqueTopLeft', material: 'legacyWireframe' })!
    const back = centroid(pathPoints(wf.faces[0]!.path))
    const front = centroid(pathPoints(wf.faces[wf.faces.length - 1]!.path))
    expect(back.x - front.x).toBeCloseTo(-14.14, 1)
    expect(back.y - front.y).toBeCloseTo(-14.14, 1)
  })

  it('an oblique camera shows the depth on the side it is named for', () => {
    const away = (cameraPreset: string) => {
      const wf = build({ cameraPreset, material: 'legacyWireframe' })!
      const back = centroid(pathPoints(wf.faces[0]!.path))
      const front = centroid(pathPoints(wf.faces[wf.faces.length - 1]!.path))
      return [Math.sign(Math.round(back.x - front.x)), Math.sign(Math.round(back.y - front.y))]
    }
    // x right, y down
    expect(away('obliqueTopRight')).toEqual([1, -1])
    expect(away('obliqueTopLeft')).toEqual([-1, -1])
    expect(away('obliqueBottomLeft')).toEqual([-1, 1])
    expect(away('obliqueBottomRight')).toEqual([1, 1])
    expect(away('obliqueLeft')).toEqual([-1, 0])
    expect(away('obliqueRight')).toEqual([1, 0])
    expect(away('obliqueTop')).toEqual([0, -1])
    expect(away('obliqueBottom')).toEqual([0, 1])
  })

  it('a contour is a line around all the shape shows, laid under its faces', () => {
    const plain = build()!
    const ringed = build({}, { contour: { wPx: 3, color: '#FF0000' } })!
    const lines = ringed.faces.filter((f) => f.stroke === '#FF0000')
    // one for every face, twice the width so the outer half is the contour, all drawn first
    expect(lines).toHaveLength(plain.faces.length)
    expect(lines.every((f) => f.color === 'transparent' && f.strokeWidthPx === 6)).toBe(true)
    expect(ringed.faces.slice(0, lines.length)).toEqual(lines)
    expect(ringed.faces.slice(lines.length)).toEqual(plain.faces)
    // no width, no line
    expect(build({}, { contour: { wPx: 0, color: '#FF0000' } })!.faces).toEqual(plain.faces)
  })

  it('a bottom bevel takes the back cap in and further back, and shows from behind', () => {
    const bevelBottom = { wPx: 20, hPx: 10, preset: 'angle' }
    const width = (d: string) => {
      const xs = pathPoints(d).filter((_, i) => i % 2 === 0)
      return Math.max(...xs) - Math.min(...xs)
    }
    // straight on from behind
    const behind = {
      cameraPreset: 'orthographicFront',
      cameraRot: { lat: 0, lon: 10800000, rev: 0 },
    }
    const flat = build(behind)!
    const bevelled = build(behind, { bevelBottom })!
    // the back cap is the first face drawn: narrower by the bevel's width on each side
    expect(width(flat.faces[0]!.path)).toBeCloseTo(200, 0)
    expect(width(bevelled.faces[0]!.path)).toBeCloseTo(160, 0)
    // and the strips of the bevel are drawn around it
    expect(bevelled.faces.length).toBeGreaterThan(flat.faces.length)
    // from the front nothing of it is seen: the same faces as without
    const front = { cameraPreset: 'orthographicFront' }
    expect(build(front, { bevelBottom })!.faces).toEqual(build(front)!.faces)
  })

  it('perspective projection shrinks the far cap', () => {
    const wf = build({ cameraPreset: 'perspectiveFront', material: 'legacyWireframe' })!
    const width = (pts: number[]) =>
      Math.max(...pts.filter((_, i) => i % 2 === 0)) -
      Math.min(...pts.filter((_, i) => i % 2 === 0))
    const backW = width(pathPoints(wf.faces[0]!.path))
    const frontW = width(pathPoints(wf.faces[wf.faces.length - 1]!.path))
    expect(frontW).toBeCloseTo(200, 1)
    expect(backW).toBeLessThan(frontW)
  })

  it('extrusionClr overrides the wall color source', () => {
    const plain = build()!
    const tinted = build({ extrusionColor: '#00FFFF' })!
    const wallOf = (ext: typeof plain) => ext.faces[1]!.color
    expect(wallOf(tinted)).not.toBe(wallOf(plain))
  })

  it('legacyWireframe renders edge strokes only', () => {
    const ext = build(
      { material: 'legacyWireframe' },
      { strokeColor: '#000000', strokeWidthPx: 1 },
    )!
    expect(ext.wireframe).toBe(true)
    for (const f of ext.faces) {
      expect(f.color).toBe('transparent')
      expect(f.stroke).toBe('#000000')
    }
  })

  it('harsh rig shades the visible walls unevenly (left saturated, top dimmer)', () => {
    const ext = build({ cameraPreset: 'isometricOffAxis1Right', lightRig: 'harsh' })!
    const walls = ext.faces.slice(0, -1)
    const lum = (c: string) => parseInt(c.slice(1, 3), 16)
    const lums = walls.map((f) => lum(f.color))
    expect(Math.max(...lums)).toBeGreaterThan(Math.min(...lums) + 20)
  })

  it('holes survive into both caps as subpaths', () => {
    const ext = buildExtrusion({
      rings: [
        [0, 0, 200, 0, 200, 100, 0, 100],
        [50, 25, 150, 25, 150, 75, 50, 75],
      ],
      w: 200,
      h: 100,
      depthPx: 40,
      zPx: 0,
      scene: scene(),
      frontColor: '#C5E0B4',
      sideColor: '#ED7D31',
    })!
    const front = ext.faces[ext.faces.length - 1]!
    expect(front.path.match(/M /g)!.length).toBe(2)
    // 8 wall candidates (4 outer + 4 inner); roughly half survive culling
    expect(ext.faces.length).toBeGreaterThanOrEqual(5)
  })
})

describe('perspective field of view', () => {
  // a 576 x 432 rectangle turned 35° about its vertical axis, as PowerPoint draws it at 1920 px
  const turned = (fov?: number, preset = 'perspectiveFront') =>
    buildExtrusion({
      rings: [[0, 0, 576, 0, 576, 432, 0, 432]],
      w: 576,
      h: 432,
      depthPx: 0,
      zPx: 0,
      scene: {
        cameraPreset: preset,
        cameraRot: { lat: 0, lon: 2100000, rev: 0 },
        ...(fov ? { cameraFov: fov * 60000 } : {}),
      },
      frontColor: '#4472C4',
      sideColor: '#4472C4',
    })!
  const span = (r: NonNullable<ReturnType<typeof buildExtrusion>>) => {
    const pts = pathPoints(r.faces.at(-1)!.path)
    const ys = pts.filter((_, i) => i % 2 === 1)
    const xs = pts.filter((_, i) => i % 2 === 0)
    return { w: Math.max(...xs) - Math.min(...xs), h: Math.max(...ys) - Math.min(...ys) }
  }
  // the eye stands 384.51 mm · tan(22.5°) / tan(fov / 2) away, 96 px to the inch
  const expected = (fov: number) => {
    const eye = ((38451 * Math.tan(Math.PI / 8)) / Math.tan((fov * Math.PI) / 360)) * (96 / 2540)
    const z = 288 * Math.sin((35 * Math.PI) / 180)
    const x = 288 * Math.cos((35 * Math.PI) / 180)
    const near = eye / (eye - z)
    const far = eye / (eye + z)
    return { w: x * near + x * far, h: 432 * near }
  }

  it.each([30, 55, 85])('fov %i° puts the eye where the outline says it is', (fov) => {
    const got = span(turned(fov))
    expect(got.h).toBeCloseTo(expected(fov).h, 1)
    expect(got.w).toBeCloseTo(expected(fov).w, 1)
  })

  it('a wider field of view brings the eye closer: the near edge grows', () => {
    const heights = [30, 55, 85].map((fov) => span(turned(fov)).h)
    expect(heights[0]!).toBeLessThan(heights[1]!)
    expect(heights[1]!).toBeLessThan(heights[2]!)
  })

  it('without a fov the preset keeps its own eye, which is the one of its default fov', () => {
    expect(span(turned())).toEqual(span(turned(45)))
    // the heroic extremes are 80° cameras
    const heroic = (fov?: number) =>
      buildExtrusion({
        rings: [[0, 0, 576, 0, 576, 432, 0, 432]],
        w: 576,
        h: 432,
        depthPx: 0,
        zPx: 0,
        scene: {
          cameraPreset: 'perspectiveHeroicExtremeLeftFacing',
          ...(fov ? { cameraFov: fov * 60000 } : {}),
        },
        frontColor: '#4472C4',
        sideColor: '#4472C4',
      })!
    const a = pathPoints(heroic().faces.at(-1)!.path)
    const b = pathPoints(heroic(80).faces.at(-1)!.path)
    a.forEach((v, i) => expect(v).toBeCloseTo(b[i]!, 0))
  })

  it('a parallel camera has no eye to move, and a fov of 0 or 180° is ignored', () => {
    const iso = (fov?: number) =>
      build({ cameraPreset: 'isometricTopUp', ...(fov ? { cameraFov: fov * 60000 } : {}) })!
    expect(iso(85).faces).toEqual(iso().faces)
    expect(span(turned(180))).toEqual(span(turned()))
  })
})

describe('top bevel on a tilted or extruded shape', () => {
  const W = 576
  const H = 432
  const bevelled = (
    bevel: { wPx: number; hPx: number; preset: string } | undefined,
    over: Partial<Scene3DProps> = {},
    depthPx = 0,
  ) =>
    buildExtrusion({
      rings: [[0, 0, W, 0, W, H, 0, H]],
      w: W,
      h: H,
      depthPx,
      zPx: 0,
      scene: { cameraPreset: 'isometricTopUp', lightRig: 'threePt', lightDir: 't', ...over },
      frontColor: '#4472C4',
      sideColor: '#4472C4',
      ...(bevel ? { bevel } : {}),
    })!
  const box = (paths: string[]) => {
    const pts = paths.flatMap(pathPoints)
    const xs = pts.filter((_, i) => i % 2 === 0)
    const ys = pts.filter((_, i) => i % 2 === 1)
    return { l: Math.min(...xs), t: Math.min(...ys), r: Math.max(...xs), b: Math.max(...ys) }
  }
  const all = (r: ReturnType<typeof bevelled>) => box(r.faces.map((f) => f.path))
  const ANGLE = { wPx: 12, hPx: 12, preset: 'angle' }

  it('the outline sits the bevel height behind the face, which is inset by the bevel width', () => {
    const plain = bevelled(undefined)
    const r = bevelled(ANGLE)
    // the face's colour under the strips, the strips of the two near edges (the far ones face
    // away from the eye), then the front cap
    expect(r.faces).toHaveLength(4)
    // seen from above, depth runs straight down the screen: 12 px of height is 9.8 px
    const drop = 12 * Math.cos(Math.asin(1 / Math.sqrt(3)))
    expect(all(r).l).toBeCloseTo(all(plain).l, 1)
    expect(all(r).r).toBeCloseTo(all(plain).r, 1)
    expect(all(r).b - all(plain).b).toBeCloseTo(drop, 0)
    expect(all(r).t - all(plain).t).toBeCloseTo(drop, 0)
    // the front cap is the last face and lies inside the unbevelled one
    const cap = box([r.faces.at(-1)!.path])
    const flat = box([plain.faces.at(-1)!.path])
    expect(cap.l).toBeGreaterThan(flat.l)
    expect(cap.r).toBeLessThan(flat.r)
    expect(cap.b).toBeLessThan(flat.b)
    // the shadow is cast from the outline, not from the smaller face
    const shadow = box([r.shadowPath!])
    expect(shadow.l).toBeCloseTo(all(r).l, 1)
    expect(shadow.b).toBeCloseTo(all(r).b, 1)
    expect(shadow.b).toBeGreaterThan(cap.b)
  })

  it('a circle bevel is a quarter round of six strips an edge; without a bevel nothing changes', () => {
    // straight-on every strip faces the eye
    const front = { cameraPreset: 'orthographicFront' }
    expect(bevelled({ wPx: 12, hPx: 12, preset: 'circle' }, front, 20).faces).toHaveLength(
      4 * 6 + 2,
    )
    expect(bevelled({ wPx: 0, hPx: 12, preset: 'circle' }).faces).toEqual(bevelled(undefined).faces)
    expect(bevelled({ wPx: 12, hPx: 0, preset: 'circle' }).faces).toEqual(bevelled(undefined).faces)
  })

  it.each([
    ['circle', 12, 12, 6],
    ['relaxedInset', 12, 12, 4],
    ['cross', 22, 12, 10],
    ['coolSlant', 26, 12, 8],
    ['angle', 12, 12, 10],
    ['softRound', 24, 8, 3],
    ['convex', 12, 12, 9],
    ['slope', 12, 12, 2],
    ['divot', 22, 22, 9],
    ['riblet', 16, 12, 7],
    ['hardEdge', 18, 12, 3],
    ['artDeco', 18, 12, 9],
  ] as const)(
    '%s: the far corner stands where PowerPoint draws it',
    (preset, wPx, hPx, belowPlainTop) => {
      // px by which the top of the picture sits below the unbevelled shape's, measured in
      // PowerPoint at 1920 px for each preset's gallery size
      const top = all(bevelled({ wPx, hPx, preset })).t - all(bevelled(undefined)).t
      expect(Math.abs(top - belowPlainTop)).toBeLessThanOrEqual(1.5)
    },
  )

  it('lit from the top: the strip of the top edge is brighter than the bottom one, the left than the right', () => {
    // straight-on with depth, so every strip faces the eye alike
    const r = bevelled(ANGLE, { cameraPreset: 'orthographicFront', material: 'matte' }, 20)
    // the first of them lies under the rest: the face's colour over the whole outline
    const strips = r.faces.slice(1, -1).filter((f) => !f.stroke)
    const at = (x: number, y: number) =>
      strips.find((f) => {
        const b = box([f.path])
        return x >= b.l && x <= b.r && y >= b.t && y <= b.b
      })!
    const lum = (c: string) =>
      0.299 * parseInt(c.slice(1, 3), 16) +
      0.587 * parseInt(c.slice(3, 5), 16) +
      0.114 * parseInt(c.slice(5, 7), 16)
    const face = lum(r.faces.at(-1)!.color)
    const top = lum(at(W / 2, 6).color)
    const bottom = lum(at(W / 2, H - 6).color)
    const left = lum(at(6, H / 2).color)
    const right = lum(at(W - 6, H / 2).color)
    expect(top).toBeGreaterThan(face)
    expect(bottom).toBeLessThan(face * 0.8)
    expect(left).toBeGreaterThan(right)
    expect(left).toBeLessThan(face)
  })

  it('the walls start under the bevel, and a wireframe has no bevel', () => {
    const flat = bevelled(undefined, {}, 30)
    const r = bevelled(ANGLE, {}, 30)
    // the walls seen from above and the cap, plus the strips of the two near edges and what lies under them
    expect(r.faces.length).toBe(flat.faces.length + 3)
    expect(all(r).b - all(flat).b).toBeCloseTo(12 * Math.cos(Math.asin(1 / Math.sqrt(3))), 0)
    const wire = bevelled(ANGLE, { material: 'legacyWireframe' }, 30)
    expect(wire.faces).toEqual(bevelled(undefined, { material: 'legacyWireframe' }, 30).faces)
  })

  it("the shape's line lies on the bevel, half its width in from the outline, and frames nothing", () => {
    const line = { strokeColor: '#FF0000', strokeWidthPx: 6 }
    const make = (bevel: typeof ANGLE | undefined, depthPx = 0, lined = true) =>
      buildExtrusion({
        rings: [[0, 0, W, 0, W, H, 0, H]],
        w: W,
        h: H,
        depthPx,
        zPx: 0,
        scene: { cameraPreset: 'isometricTopUp', lightRig: 'threePt', lightDir: 't' },
        frontColor: '#4472C4',
        sideColor: '#4472C4',
        ...(lined ? line : {}),
        ...(bevel ? { bevel } : {}),
      })!
    const red = (c: string) =>
      parseInt(c.slice(1, 3), 16) >
      2 * Math.max(parseInt(c.slice(3, 5), 16), parseInt(c.slice(5, 7), 16))
    for (const depthPx of [0, 30]) {
      const r = make(ANGLE, depthPx)
      const bare = make(ANGLE, depthPx, false)
      expect(r.faces.filter((f) => f.stroke)).toHaveLength(0)
      // each strip seen is cut in two where the line ends: the outer piece red, the inner blue
      const lined = r.faces.filter((f) => red(f.color))
      const strips = bare.faces.length - 2 - (depthPx ? 2 : 0)
      expect(lined).toHaveLength(strips)
      expect(r.faces).toHaveLength(bare.faces.length + strips)
      // the front face is the last thing drawn, with its own fill
      expect(r.faces.at(-1)).toEqual(bare.faces.at(-1))
    }
    // without a bevel the line stays on the front cap, as it was
    const plain = make(undefined, 30)
    expect(plain.faces.at(-1)!.stroke).toBe('#FF0000')
    expect(plain.faces.at(-1)!.color).not.toBe('transparent')
    expect(plain.faces.filter((f) => f.stroke)).toHaveLength(1)
  })

  it('a bevel at the back is the colour of the line, the walls the colour of the depth', () => {
    const behind = (strokeColor?: string) =>
      buildExtrusion({
        rings: [[0, 0, W, 0, W, H, 0, H]],
        w: W,
        h: H,
        depthPx: 30,
        zPx: 0,
        scene: {
          cameraPreset: 'orthographicFront',
          cameraRot: { lat: 0, lon: 150 * 60000, rev: 0 },
          extrusionColor: '#00B050',
        },
        frontColor: '#4472C4',
        sideColor: '#00B050',
        bevelBottom: ANGLE,
        ...(strokeColor ? { strokeColor, strokeWidthPx: 2 } : {}),
      })!
    const hue = (c: string) => [1, 3, 5].map((i) => parseInt(c.slice(i, i + 2), 16))
    const top = (c: string) => hue(c).indexOf(Math.max(...hue(c)))
    const tones = (r: ReturnType<typeof behind>) => r.faces.map((f) => top(f.color))
    const bare = tones(behind())
    const lined = tones(behind('#FF0000'))
    // no line: the bevel is the fill's blue, the wall green
    expect(bare).not.toContain(0)
    expect(bare.filter((t) => t === 1)).toHaveLength(1)
    // with one the same strips are red, the wall still green, the back cap still blue
    expect(lined).toHaveLength(bare.length)
    expect(lined.filter((t) => t === 1)).toHaveLength(1)
    expect(lined.filter((t) => t === 0).length).toBeGreaterThan(0)
    expect(lined[0]).toBe(2)
  })

  it('seen from behind, the line goes with the front cap it belongs to', () => {
    const behind = (lon: number) =>
      buildExtrusion({
        rings: [[0, 0, W, 0, W, H, 0, H]],
        w: W,
        h: H,
        depthPx: 30,
        zPx: 0,
        scene: {
          cameraPreset: 'orthographicFront',
          cameraRot: { lat: 0, lon: lon * 60000, rev: 0 },
        },
        frontColor: '#4472C4',
        sideColor: '#4472C4',
        strokeColor: '#FF0000',
        strokeWidthPx: 2,
      })!
    // turned past edge-on: the back cap and a wall face the eye, the front cap does not
    const back = behind(150)
    expect(back.faces.length).toBeGreaterThan(0)
    expect(back.faces.filter((f) => f.stroke)).toHaveLength(0)
    // turned a little: the cap is seen, and its line is the last thing drawn
    const front = behind(30)
    expect(front.faces.filter((f) => f.stroke)).toHaveLength(1)
    expect(front.faces.at(-1)!.stroke).toBe('#FF0000')
  })

  it('a hole is bevelled into the material around it', () => {
    const ring = buildExtrusion({
      rings: [
        [0, 0, 200, 0, 200, 200, 0, 200],
        [60, 60, 140, 60, 140, 140, 60, 140],
      ],
      w: 200,
      h: 200,
      depthPx: 0,
      zPx: 0,
      scene: { cameraPreset: 'isometricTopUp' },
      frontColor: '#4472C4',
      sideColor: '#4472C4',
      bevel: { wPx: 10, hPx: 10, preset: 'angle' },
    })!
    const cap = ring.faces
      .at(-1)!
      .path.split('Z')
      .filter((p) => p.trim())
    expect(cap).toHaveLength(2)
    const plain = buildExtrusion({
      rings: [
        [0, 0, 200, 0, 200, 200, 0, 200],
        [60, 60, 140, 60, 140, 140, 60, 140],
      ],
      w: 200,
      h: 200,
      depthPx: 0,
      zPx: 0,
      scene: { cameraPreset: 'isometricTopUp' },
      frontColor: '#4472C4',
      sideColor: '#4472C4',
    })!
    const holes = [ring, plain].map((r) => box([r.faces.at(-1)!.path.split('Z')[1]! + 'Z']))
    // the hole of the face is wider than the hole of the outline
    expect(holes[0]!.r - holes[0]!.l).toBeGreaterThan(holes[1]!.r - holes[1]!.l)
  })
})

describe('a bevel wider than the shape allows', () => {
  it('a corner rounder than the inset comes to one sharp corner, not through itself', () => {
    const ring = roundRectRing(136, 104, 21, 6)
    const { pts, reach } = insetRingWithin(ring, [ring], 27)
    const seen = new Set<string>()
    for (let i = 0; i < pts.length; i += 2)
      seen.add(`${pts[i]!.toFixed(1)},${pts[i + 1]!.toFixed(1)}`)
    expect([...seen].sort()).toEqual(['109.0,27.0', '109.0,77.0', '27.0,27.0', '27.0,77.0'])
    expect(Math.min(...reach!)).toBeCloseTo(27, 1)
    // an inset the corners can take is the plain mitre
    expect(insetRingWithin(ring, [ring], 10)).toEqual({ pts: insetRing(ring, [ring], 10) })
  })

  it('an arrow narrower than twice the inset stops on its ridge, inside the outline', () => {
    // a left-right arrow 134 x 48: heads 24 long, shaft 24 thick
    const ring = [0, 24, 24, 0, 24, 12, 110, 12, 110, 0, 134, 24, 110, 48, 110, 36, 24, 36, 24, 48]
    const { pts, reach } = insetRingWithin(ring, [ring], 27)
    for (let i = 0; i < pts.length; i += 2) {
      expect(pts[i + 1]!).toBeCloseTo(24, 0)
      expect(pts[i]!).toBeGreaterThan(0)
      expect(pts[i]!).toBeLessThan(134)
    }
    expect(Math.max(...reach!)).toBeLessThan(14)
    const ext = buildExtrusion({
      rings: [ring],
      w: 134,
      h: 48,
      depthPx: 0,
      zPx: 0,
      scene: { cameraPreset: 'orthographicFront', cameraRot: { lat: 0, lon: 0, rev: 60000 } },
      frontColor: '#A6A6A6',
      sideColor: '#A6A6A6',
      bevel: { wPx: 27, hPx: 5, preset: 'softRound' },
    })!
    // (the camera only turns it in its plane: every face stays within the arrow's reach)
    const far = ext.faces
      .flatMap((f) => (f.path.match(/-?\d+(\.\d+)?/g) ?? []).map(Number))
      .reduce((m, v, i, a) => (i % 2 ? Math.max(m, Math.hypot(a[i - 1]! - 67, v - 24)) : m), 0)
    expect(far).toBeLessThanOrEqual(67.5)
  })

  const toothed = (n: number, amp: number) =>
    Array.from({ length: n }, (_, i) => {
      const a = (i / n) * Math.PI * 2
      const rad = 100 + (i % 2 ? amp : -amp)
      return [200 + rad * Math.cos(a), 200 + rad * Math.sin(a)]
    }).flat()
  const bevelled = (rings: number[][], wPx: number) =>
    buildExtrusion({
      rings,
      w: 400,
      h: 400,
      depthPx: 10,
      zPx: 0,
      scene: { cameraPreset: 'isometricTopUp' },
      frontColor: '#4472C4',
      sideColor: '#4472C4',
      bevel: { wPx, hPx: 8, preset: 'circle' },
    })!

  it('a finely toothed outline still gets its whole bevel, inside the shape', () => {
    const ring = toothed(1600, 2)
    const { pts, reach } = insetRingWithin(ring, [ring], 20)
    expect(Math.min(...reach!)).toBeGreaterThan(19)
    for (let i = 0; i < pts.length; i += 2) {
      const r = Math.hypot(pts[i]! - 200, pts[i + 1]! - 200)
      expect(r).toBeLessThan(98 - 19)
      expect(r).toBeGreaterThan(98 - 23)
    }
  })

  it('many vertices that stop short cost little more than the plain mitre', () => {
    const stems = Array.from({ length: 40 }, (_, g) =>
      Array.from({ length: 30 }, (_, i) => [
        (g % 10) * 30 + 10 + 3 * Math.cos((i / 30) * 6.283),
        Math.floor(g / 10) * 40 + 15 + 14 * Math.sin((i / 30) * 6.283),
      ]).flat(),
    )
    const comb: number[] = []
    for (let i = 0; i < 500; i++) comb.push(i * 8, 40, i * 8, 0, i * 8 + 4, 0, i * 8 + 4, 40)
    comb.push(4000, 40, 4000, 50, 0, 50)
    const t = performance.now()
    expect(bevelled(stems, 6).faces.length).toBeGreaterThan(1000)
    expect(bevelled([toothed(800, 3)], 8).faces.length).toBeGreaterThan(1000)
    expect(bevelled([toothed(1600, 2)], 20).faces.length).toBeGreaterThan(1000)
    expect(insetRingWithin(comb, [comb], 8).reach).toBeDefined()
    // (walked again for every strip against every edge these took over ten seconds)
    expect(performance.now() - t).toBeLessThan(2500)
  })
})
