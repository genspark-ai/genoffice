/** A picture's camera, depth and bevel: the plane map agrees with the shape pass, the warp pieces agree with the map, and the render node carries both. */
import { describe, expect, it } from 'vitest'
import type { Slide } from '@genoffice/pptx-engine'
import { buildRenderSlide } from '../src/build-slide'
import { pictureProjection, warpTriangles } from '../src/picture-3d'
import type { PictureRenderNode } from '../src/render-tree'
import { buildExtrusion, projectPlanePoint, type Scene3DProps } from '../src/scene3d'

const W = 576
const H = 432
const RECT = [[0, 0, W, 0, W, H, 0, H]]
const PX_PER_EMU = 1 / 6350
const nums = (d: string) => (d.match(/-?[\d.]+/g) ?? []).map(Number)
const project = (scene: Scene3DProps, extra: object = {}) =>
  pictureProjection({ scene, w: W, h: H, rings: RECT, scale: PX_PER_EMU, padPx: 0, ...extra })

/** The four corners as the shape pass draws a rectangle's front cap under the same scene */
const shapeCorners = (scene: Scene3DProps) =>
  nums(
    buildExtrusion({
      rings: RECT,
      w: W,
      h: H,
      depthPx: 0,
      zPx: (scene.zEmu ?? 0) * PX_PER_EMU,
      scene,
      frontColor: '#4472C4',
      sideColor: '#4472C4',
    })!.faces[0]!.path,
  )

describe('plane map of a picture', () => {
  const cameras: Array<[string, Scene3DProps]> = [
    ['isometric', { cameraPreset: 'isometricTopUp' }],
    ['isometric off axis', { cameraPreset: 'isometricOffAxis1Right' }],
    ['oblique with a z shift', { cameraPreset: 'obliqueTopRight', zEmu: 254000 }],
    [
      'own rotation',
      { cameraPreset: 'orthographicFront', cameraRot: { lat: 0, lon: 2100000, rev: 600000 } },
    ],
    ['perspective', { cameraPreset: 'perspectiveRelaxed' }],
    ['perspective, contrasting', { cameraPreset: 'perspectiveContrastingRightFacing' }],
    [
      'perspective with a field of view',
      {
        cameraPreset: 'perspectiveFront',
        cameraFov: 5100000,
        cameraRot: { lat: 0, lon: 2100000, rev: 0 },
      },
    ],
    [
      'legacy perspective with a z shift',
      { cameraPreset: 'legacyPerspectiveTopLeft', zEmu: 254000 },
    ],
  ]
  for (const [name, scene] of cameras) {
    it(`${name}: the frame's corners land where a rectangle's do`, () => {
      const p = project(scene)!.projection!
      const want = shapeCorners(scene)
      const got = [
        [0, 0],
        [W, 0],
        [W, H],
        [0, H],
      ].flatMap(([x, y]) => projectPlanePoint(p.matrix, x!, y!)!)
      got.forEach((v, i) => expect(v).toBeCloseTo(want[i]!, 1))
      expect(p.matrix[8]).toBe(1)
      // a plane that stays square to the eye has no perspective row, whatever the camera
      expect(p.affine).toBe(!/^perspective/.test(scene.cameraPreset))
    })
  }

  it('a parallel camera maps the centre of the frame to itself and keeps midpoints', () => {
    const { matrix } = project({ cameraPreset: 'isometricLeftDown' })!.projection!
    const at = (x: number, y: number) => projectPlanePoint(matrix, x, y)!
    expect(at(W / 2, H / 2)[0]).toBeCloseTo(W / 2, 6)
    expect(at(W / 2, H / 2)[1]).toBeCloseTo(H / 2, 6)
    const [a, b, mid] = [at(0, 0), at(W, H), at(W / 2, H / 2)]
    expect((a[0] + b[0]) / 2).toBeCloseTo(mid[0], 6)
  })

  it('a perspective camera square to a picture with depth only scales it', () => {
    const p = project({
      cameraPreset: 'perspectiveFront',
      cameraFov: 5400000,
      extrusionEmu: 25400,
      bevelTop: { wEmu: 304800, hEmu: 152400, preset: 'hardEdge' },
    })!.projection!
    expect(p.affine).toBe(true)
    expect(p.matrix.slice(6)).toEqual([0, 0, 1])
    expect(p.matrix[0]).toBeGreaterThan(0.9)
    expect(p.matrix[0]).toBeLessThan(1)
    expect(p.matrix[1]).toBe(0)
  })

  it('a wider field of view foreshortens more', () => {
    const farEdge = (fov: number) => {
      const { matrix } = project({
        cameraPreset: 'perspectiveFront',
        cameraFov: fov * 60000,
        cameraRot: { lat: 0, lon: 2100000, rev: 0 },
      })!.projection!
      const left = projectPlanePoint(matrix, 0, H)![1] - projectPlanePoint(matrix, 0, 0)![1]
      const right = projectPlanePoint(matrix, W, H)![1] - projectPlanePoint(matrix, W, 0)![1]
      return Math.min(left, right) / Math.max(left, right)
    }
    expect(farEdge(85)).toBeLessThan(farEdge(55))
    expect(farEdge(55)).toBeLessThan(farEdge(30))
    expect(farEdge(30)).toBeLessThan(1)
  })

  it('seen from behind, the picture is itself, mirrored', () => {
    const { matrix, behind } = project({
      cameraPreset: 'perspectiveFront',
      cameraRot: { lat: 0, lon: 10800000, rev: 0 },
    })!.projection!
    expect(projectPlanePoint(matrix, 0, 0)![0]).toBeCloseTo(W, 3)
    expect(projectPlanePoint(matrix, W, 0)![0]).toBeCloseTo(0, 3)
    expect(behind).toHaveLength(0)
  })

  it('a camera that leaves the picture as it is draws nothing', () => {
    expect(project({ cameraPreset: 'orthographicFront' })).toBeNull()
    expect(project({ cameraPreset: 'perspectiveFront' })).toBeNull()
    expect(
      project({ cameraPreset: 'orthographicFront', cameraRot: { lat: 0, lon: 0, rev: 600000 } }),
    ).toEqual({ spinDeg: -10 })
  })
})

describe('bevel, depth and material on a picture', () => {
  const BEVEL = { wEmu: 76200, hEmu: 76200, preset: 'circle' }
  const alpha = (c: string) => parseInt(c.slice(7), 16) / 255
  const centre = (d: string) => {
    const n = nums(d)
    const xs = n.filter((_, i) => i % 2 === 0)
    const ys = n.filter((_, i) => i % 2 === 1)
    return [xs.reduce((a, b) => a + b) / xs.length, ys.reduce((a, b) => a + b) / ys.length]
  }

  it('straight on: bands of white along the top and black along the bottom and right, on the flat frame', () => {
    const p = project({
      cameraPreset: 'orthographicFront',
      lightRig: 'threePt',
      lightDir: 't',
      bevelTop: BEVEL,
    })!.projection!
    expect(p.matrix).toEqual([1, 0, 0, 0, 1, 0, 0, 0, 1])
    expect(p.affine).toBe(true)
    expect(p.behind).toHaveLength(0)
    expect(p.bounds).toEqual({ x: 0, y: 0, w: W, h: H })
    expect(p.veils.every((v) => v.veil && /^#(000000|FFFFFF)[0-9a-f]{2}$/.test(v.color))).toBe(true)
    const near = (edge: 'top' | 'bottom' | 'right') =>
      p.veils.filter((v) => {
        const [x, y] = centre(v.path)
        return edge === 'top' ? y! < 12 : edge === 'bottom' ? y! > H - 12 : x! > W - 12
      })
    const net = (vs: typeof p.veils) =>
      vs.reduce((s, v) => s + (v.color.startsWith('#FFFFFF') ? 1 : -1) * alpha(v.color), 0)
    expect(near('top').length).toBeGreaterThan(0)
    expect(net(near('top'))).toBeGreaterThan(0)
    expect(net(near('bottom'))).toBeLessThan(0)
    expect(net(near('right'))).toBeLessThan(net(near('bottom')))
    // 6 pt on this frame is 12 px: no band reaches further in
    for (const v of p.veils) {
      const [x, y] = centre(v.path)
      expect(Math.min(x!, y!, W - x!, H - y!)).toBeLessThan(12)
    }
  })

  it('the flat material shows no bevel', () => {
    expect(
      project({ cameraPreset: 'orthographicFront', material: 'flat', bevelTop: BEVEL }),
    ).toBeNull()
  })

  it('tilted: the bands lie on the projected frame', () => {
    const p = project({ cameraPreset: 'isometricTopUp', bevelTop: BEVEL })!.projection!
    expect(p.veils.length).toBeGreaterThan(0)
    const outline = nums(p.silhouette)
    const xs = outline.filter((_, i) => i % 2 === 0)
    const ys = outline.filter((_, i) => i % 2 === 1)
    for (const v of p.veils) {
      const [x, y] = centre(v.path)
      expect(x!).toBeGreaterThan(Math.min(...xs))
      expect(x!).toBeLessThan(Math.max(...xs))
      expect(y!).toBeGreaterThan(Math.min(...ys))
      expect(y!).toBeLessThan(Math.max(...ys))
    }
    // the outline is the frame under the same map
    const corner = projectPlanePoint(p.matrix, 0, 0)!
    expect(outline[0]).toBeCloseTo(corner[0], 1)
    expect(outline[1]).toBeCloseTo(corner[1], 1)
  })

  it('depth: walls behind the picture, in the line colour or the extrusion colour', () => {
    const scene = { cameraPreset: 'isometricLeftDown', extrusionEmu: 457200 }
    const plain = project(scene)!.projection!
    expect(plain.behind.length).toBeGreaterThan(0)
    expect(plain.veils).toHaveLength(0)
    const flat = project({ cameraPreset: 'isometricLeftDown' })!.projection!
    expect(flat.behind).toHaveLength(0)
    expect(plain.bounds.w * plain.bounds.h).toBeGreaterThan(flat.bounds.w * flat.bounds.h)
    const red = project({ ...scene, extrusionColor: '#FF0000' })!.projection!
    const isRed = (c: string) => parseInt(c.slice(1, 3), 16) > parseInt(c.slice(3, 5), 16) * 2
    expect(red.behind.every((f) => isRed(f.color))).toBe(true)
    expect(plain.behind.some((f) => isRed(f.color))).toBe(false)
    const lined = project(scene, { strokeColor: '#FF0000' })!.projection!
    expect(lined.behind.every((f) => isRed(f.color))).toBe(true)
  })

  it('the material changes the walls', () => {
    const walls = (material?: string) =>
      project({
        cameraPreset: 'isometricLeftDown',
        extrusionEmu: 457200,
        ...(material ? { material } : {}),
      })!
        .projection!.behind.map((f) => f.color)
        .join()
    expect(walls('metal')).not.toBe(walls('matte'))
  })

  it("with a line, the bevel starts at the line's outer edge", () => {
    const p = project(
      { cameraPreset: 'orthographicFront', bevelTop: BEVEL },
      { padPx: 10, strokeColor: '#FFFFFF' },
    )!.projection!
    const xs = nums(p.silhouette).filter((_, i) => i % 2 === 0)
    expect(Math.min(...xs)).toBeCloseTo(-10, 5)
    expect(Math.max(...xs)).toBeCloseTo(W + 10, 5)
    const outermost = Math.min(...p.veils.flatMap((v) => nums(v.path)))
    expect(outermost).toBeCloseTo(-10, 5)
    expect(p.bounds).toEqual({ x: -10, y: -10, w: W + 20, h: H + 20 })
  })

  it('the line widens what is drawn', () => {
    const scene = { cameraPreset: 'isometricTopUp' }
    const thin = project(scene)!.projection!.bounds
    const thick = project(scene, { padPx: 10 })!.projection!.bounds
    expect(thick.w).toBeGreaterThan(thin.w + 10)
    expect(thick.x).toBeLessThan(thin.x)
  })
})

describe('warp pieces', () => {
  const SRC = { x: -4, y: -4, w: W + 8, h: H + 8 }

  it('each triangle carries its corners where the map does', () => {
    const { matrix } = project({ cameraPreset: 'perspectiveContrastingLeftFacing' })!.projection!
    const tris = warpTriangles(matrix, SRC, 8)
    expect(tris).toHaveLength(8 * 8 * 2)
    const cellW = SRC.w / 8
    const cellH = SRC.h / 8
    const [first] = tris
    const src = [
      [SRC.x, SRC.y],
      [SRC.x + cellW, SRC.y],
      [SRC.x, SRC.y + cellH],
    ]
    src.forEach(([x, y], k) => {
      const [a, b, c, d, e, f] = first!.m
      const want = projectPlanePoint(matrix, x!, y!)!
      expect(a * x! + c * y! + e).toBeCloseTo(want[0], 6)
      expect(b * x! + d * y! + f).toBeCloseTo(want[1], 6)
      expect(first!.dst[k * 2]).toBeCloseTo(want[0], 6)
      expect(first!.dst[k * 2 + 1]).toBeCloseTo(want[1], 6)
    })
  })

  it('more cells stay closer to the map inside a cell', () => {
    const { matrix } = project({ cameraPreset: 'perspectiveHeroicExtremeLeftFacing' })!.projection!
    const err = (cells: number) => {
      const [t] = warpTriangles(matrix, SRC, cells)
      const x = SRC.x + SRC.w / cells / 3
      const y = SRC.y + SRC.h / cells / 3
      const [a, b, c, d, e, f] = t!.m
      const want = projectPlanePoint(matrix, x, y)!
      return Math.hypot(a * x + c * y + e - want[0], b * x + d * y + f - want[1])
    }
    expect(err(24)).toBeLessThan(err(4))
    expect(err(24)).toBeLessThan(0.1)
  })

  it('under a parallel camera every piece is the same transform', () => {
    const { matrix } = project({ cameraPreset: 'isometricRightUp' })!.projection!
    const tris = warpTriangles(matrix, SRC, 3)
    for (const t of tris) t.m.forEach((v, i) => expect(v).toBeCloseTo(tris[0]!.m[i]!, 9))
    expect(tris[0]!.m[0]).toBeCloseTo(matrix[0]!, 9)
    expect(tris[0]!.m[1]).toBeCloseTo(matrix[3]!, 9)
  })
})

describe('picture render node', () => {
  const SIZE = { cx: 12192000, cy: 6858000 }
  const OFFSET = { x: 4267200, y: 2057400, cx: 3657600, cy: 2743200 }
  const pictureOf = (scene3d: object, extra: object = {}) => {
    const el = {
      type: 'picture',
      id: 'p1',
      name: 'Picture',
      dataUrl: 'data:image/png;base64,AAAA',
      transform: { offset: OFFSET, rot: 0, flipH: false, flipV: false },
      scene3d,
      ...extra,
    }
    const slide = { elements: [el], decorations: [] } as unknown as Slide
    return buildRenderSlide(slide, SIZE, { fitWidthPx: 1920 }).nodes[0] as PictureRenderNode
  }

  it('keeps the flat frame as its box and carries the drawing beside it', () => {
    const node = pictureOf({ cameraPreset: 'perspectiveRelaxed' })
    expect(node.box).toMatchObject({ x: 672, y: 324, w: 576, h: 432, rotationDeg: 0 })
    expect(node.projection?.affine).toBe(false)
    const top =
      projectPlanePoint(node.projection!.matrix, 576, 0)![0] -
      projectPlanePoint(node.projection!.matrix, 0, 0)![0]
    const bottom =
      projectPlanePoint(node.projection!.matrix, 576, 432)![0] -
      projectPlanePoint(node.projection!.matrix, 0, 432)![0]
    expect(top).toBeLessThan(bottom)
  })

  it('the 180 degree mirror stays a flip of the box', () => {
    const node = pictureOf({
      cameraPreset: 'orthographicFront',
      cameraRot: { lat: 0, lon: 10800000, rev: 0 },
    })
    expect(node.box.flipH).toBe(true)
    expect(node.projection).toBeUndefined()
  })

  it('an oval picture is bevelled along the oval', () => {
    const node = pictureOf(
      {
        cameraPreset: 'orthographicFront',
        bevelTop: { wEmu: 76200, hEmu: 76200, preset: 'circle' },
      },
      { presetGeometry: 'ellipse' },
    )
    const corner = node.projection!.veils.some((v) => {
      const [x, y] = nums(v.path)
      return x! < 20 && y! < 20
    })
    expect(corner).toBe(false)
    expect(node.projection!.veils.length).toBeGreaterThan(40)
  })

  it('the line reaches the walls and the bounds', () => {
    const node = pictureOf(
      { cameraPreset: 'isometricLeftDown', extrusionEmu: 457200 },
      { stroke: { fill: { type: 'solid', color: '#FF0000' }, width: 127000 } },
    )
    expect(node.stroke?.widthPx).toBeCloseTo(20, 0)
    expect(node.projection!.behind.length).toBeGreaterThan(0)
    const bare = pictureOf({ cameraPreset: 'isometricLeftDown', extrusionEmu: 457200 })
    expect(node.projection!.bounds.w).toBeGreaterThan(bare.projection!.bounds.w)
  })

  it('a turn in the plane with a bevel turns the box and keeps the bands', () => {
    const node = pictureOf({
      cameraPreset: 'orthographicFront',
      cameraRot: { lat: 0, lon: 0, rev: 600000 },
      bevelTop: { wEmu: 76200, hEmu: 76200, preset: 'angle' },
    })
    expect(node.box.rotationDeg).toBe(-10)
    expect(node.projection!.veils.length).toBeGreaterThan(0)
  })
})

describe('the contour of a picture', () => {
  const contour = { wEmu: 38100, color: '#C00000' }
  const width = 38100 * PX_PER_EMU

  it('is drawn straight on, under the picture and around its outline', () => {
    expect(project({ cameraPreset: 'orthographicFront' })).toBeNull()
    const flat = project({ cameraPreset: 'orthographicFront', contour })!.projection!
    expect(flat.behind).toEqual([
      {
        path: expect.any(String),
        color: 'transparent',
        stroke: '#C00000',
        strokeWidthPx: width * 2,
      },
    ])
    expect(nums(flat.behind[0]!.path)).toEqual([0, 0, W, 0, W, H, 0, H])
    // the frame the drawing needs grows by the line
    expect(flat.bounds).toEqual({ x: -width, y: -width, w: W + 2 * width, h: H + 2 * width })
  })

  it('goes around a picture turned to show its back, which is drawn as itself mirrored', () => {
    const behind = {
      cameraPreset: 'isometricTopUp',
      cameraRot: { lat: 1800000, lon: 9000000, rev: 0 },
    }
    const ringed = project({ ...behind, contour })!.projection!
    expect(ringed.behind.filter((f) => f.stroke === '#C00000')).toHaveLength(1)
    expect(project(behind)!.projection!.behind).toEqual([])
  })

  it('goes around a tilted picture that has no walls of its own to show it', () => {
    const tilted = project({ cameraPreset: 'isometricTopUp', contour })!.projection!
    const lines = tilted.behind.filter((f) => f.stroke === '#C00000')
    expect(lines).toHaveLength(1)
    const plain = project({ cameraPreset: 'isometricTopUp' })!.projection!
    expect(tilted.bounds.w).toBeGreaterThan(plain.bounds.w)
  })
})

describe('the bevel of a picture as relief', () => {
  const BEVEL = { wEmu: 152400, hEmu: 114300, preset: 'circle' }
  const bw = BEVEL.wEmu * PX_PER_EMU
  const mid = (pts: number[]) => {
    const xs = pts.filter((_, i) => i % 2 === 0)
    const ys = pts.filter((_, i) => i % 2 === 1)
    return [xs.reduce((a, b) => a + b) / xs.length, ys.reduce((a, b) => a + b) / ys.length]
  }
  const lum = (g: number[]) => 0.2126 * g[0]! + 0.7152 * g[1]! + 0.0722 * g[2]!

  it('a picture with neither bevel nor depth carries no mesh, whatever the camera', () => {
    for (const scene of [
      { cameraPreset: 'isometricTopUp' },
      { cameraPreset: 'perspectiveRelaxed' },
      { cameraPreset: 'orthographicFront', contour: { wEmu: 25400, color: '#FF0000' } },
    ])
      expect(project(scene)?.projection?.relief).toBeUndefined()
  })

  it("depth alone: the walls are drawn out of the picture's own edge, and the whole frame is the lit face", () => {
    const scene = { cameraPreset: 'isometricLeftDown', extrusionEmu: 457200 }
    const p = project(scene)!.projection!
    const r = p.relief!
    // two walls face this camera, two triangles each
    expect(r.faces).toHaveLength(4)
    for (const f of r.faces) {
      expect(f.inner).toBeUndefined()
      // the piece of the bitmap a wall shows is the sliver just inside one edge of the frame
      const xs = [f.src![0]!, f.src![2]!, f.src![4]!]
      const ys = [f.src![1]!, f.src![3]!, f.src![5]!]
      const thin = (v: number[], side: number) =>
        v.every((n) => Math.abs(n - side) >= 0.5 && Math.abs(n - side) <= 1.5)
      expect(thin(xs, 0) || thin(xs, W) || thin(ys, 0) || thin(ys, H)).toBe(true)
    }
    // the walls it draws lie where the plain ones do
    const plain = p.behind.flatMap((f) => nums(f.path))
    const box = (v: number[], k: number) => [
      Math.min(...v.filter((_, i) => i % 2 === k)),
      Math.max(...v.filter((_, i) => i % 2 === k)),
    ]
    const drawn = r.faces.flatMap((f) => f.dst)
    for (const k of [0, 1]) {
      expect(box(drawn, k)[0]!).toBeGreaterThanOrEqual(box(plain, k)[0]! - 0.01)
      expect(box(drawn, k)[1]!).toBeLessThanOrEqual(box(plain, k)[1]! + 0.01)
    }
    expect(nums(r.cap!.path)).toHaveLength(8)
    r.cap!.plane.forEach((v, i) => expect(v).toBeCloseTo(p.matrix[i]!, 9))
    expect(lum(r.face.gain)).toBeGreaterThan(1)
    // a wall that faces away from the key light is darker than the face
    expect(Math.min(...r.faces.map((f) => lum(f.gain)))).toBeLessThan(0.5)
    // walls of a colour of their own are not the picture's
    expect(project({ ...scene, extrusionColor: '#FF0000' })!.projection!.relief).toBeUndefined()
  })

  it('the face takes the light of the rig: tinted under a coloured one, brightest where the highlight meets the eye', () => {
    const face = (scene: Scene3DProps) =>
      project({ bevelTop: BEVEL, ...scene })!.projection!.relief!.face
    const threePt = face({ cameraPreset: 'orthographicFront', lightRig: 'threePt', lightDir: 't' })
    // PowerPoint: a picture's face under threePt is 1.04 times the bitmap plus 5
    expect(threePt.gain[0]).toBeCloseTo(1.044, 2)
    expect(threePt.gain[1]).toBe(threePt.gain[0])
    expect(threePt.add).toBeGreaterThanOrEqual(4)
    expect(threePt.add).toBeLessThanOrEqual(7)
    // under sunset: 0.86, 0.70, 0.54 of the bitmap
    const sunset = face({ cameraPreset: 'orthographicFront', lightRig: 'sunset', lightDir: 'tl' })
    expect(sunset.gain[0]).toBeCloseTo(0.86, 1)
    expect(sunset.gain[1]).toBeCloseTo(0.7, 1)
    expect(sunset.gain[2]).toBeCloseTo(0.54, 1)
    expect(sunset.add).toBeLessThan(2)
    // under a camera the same light, with the highlight where the eye now is
    const iso = face({ cameraPreset: 'isometricTopUp' })
    const relaxed = face({ cameraPreset: 'perspectiveRelaxed' })
    expect(iso.gain).toEqual(threePt.gain)
    expect(iso.add).toBeLessThan(2)
    expect(relaxed.gain).toEqual(threePt.gain)
    expect(relaxed.add).toBeGreaterThan(25)
  })

  it('straight on: the picture stays where it is and each strip is lit for the way it leans', () => {
    const p = project({
      cameraPreset: 'orthographicFront',
      lightRig: 'threePt',
      lightDir: 't',
      bevelTop: BEVEL,
    })!.projection!
    const r = p.relief!
    expect(r.cap).toBeUndefined()
    // ten strips of the quarter round on each of the four edges
    expect(r.faces).toHaveLength(40)
    expect(r.faces.every((f) => f.src === undefined && f.dst.length === 8)).toBe(true)
    const top = r.faces.filter((f) => mid(f.dst)[1]! < bw)
    const bottom = r.faces.filter((f) => mid(f.dst)[1]! > H - bw)
    expect(top.length).toBe(10)
    expect(bottom.length).toBe(10)
    // the light on a mid grey: what it is multiplied by, and the highlight over it
    const light = (f: { gain: number[]; add: number }) => lum(f.gain) + f.add / 128
    const mean = (fs: typeof r.faces) => fs.reduce((s, f) => s + light(f), 0) / fs.length
    expect(mean(top)).toBeGreaterThan(light(r.face) + 0.02)
    expect(mean(bottom)).toBeLessThan(light(r.face) - 0.1)
    // PowerPoint: the top band's highlight adds 58 where it leans 23 degrees
    expect(Math.max(...top.map((f) => f.add))).toBeGreaterThan(48)
    expect(Math.max(...top.map((f) => f.add))).toBeLessThan(68)
    // no steps: each strip runs from its own light to the next strip's across its width,
    // and the innermost ends on the face's
    const inward = [...bottom].sort((a, b) => mid(b.dst)[1]! - mid(a.dst)[1]!)
    inward.forEach((f, i) => {
      const next = inward[i + 1] ?? r.face
      expect(f.inner!.gain).toEqual(next.gain)
      expect(f.inner!.add).toBe(next.add)
      // the line the light runs along crosses the strip, top to bottom here
      const [x0, y0, x1, y1] = f.inner!.axis
      expect(x1).toBeCloseTo(x0!, 6)
      expect(y1!).toBeLessThan(y0!)
    })
    expect(r.faces.every((f) => f.add >= 0 && f.add <= 255)).toBe(true)
  })

  it('a chamfer is one flat strip a side: no light runs across it', () => {
    const r = project({
      cameraPreset: 'orthographicFront',
      bevelTop: { ...BEVEL, preset: 'angle' },
    })!.projection!.relief!
    expect(r.faces).toHaveLength(4)
    expect(r.faces.every((f) => f.inner === undefined)).toBe(true)
  })

  it('tilted: the face is raised by the bevel height and the strips run from it down to the outline', () => {
    const scene = { cameraPreset: 'isometricTopUp', bevelTop: BEVEL }
    const p = project(scene)!.projection!
    const r = p.relief!
    expect(r.cap).toBeDefined()
    // the outline keeps the plane the flat picture is drawn on; the face has its own
    const flat = project({ cameraPreset: 'isometricTopUp' })!.projection!
    const rise = BEVEL.hEmu * PX_PER_EMU
    const lowered = projectPlanePoint(p.matrix, W / 2, H / 2)!
    const raised = projectPlanePoint(r.cap!.plane, W / 2, H / 2)!
    const plain = projectPlanePoint(flat.matrix, W / 2, H / 2)!
    expect(raised[0]).toBeCloseTo(plain[0], 6)
    expect(raised[1]).toBeCloseTo(plain[1], 6)
    expect(Math.hypot(raised[0] - lowered[0], raised[1] - lowered[1])).toBeGreaterThan(rise * 0.3)
    // the face is the outline moved in by the bevel width
    const cap = nums(r.cap!.path)
    const corner = projectPlanePoint(r.cap!.plane, bw, bw)!
    expect(
      cap.some(
        (_, i) => i % 2 === 0 && Math.hypot(cap[i]! - corner[0], cap[i + 1]! - corner[1]) < 0.05,
      ),
    ).toBe(true)
    // every piece is a triangle of the bitmap; one on the outline is drawn on the outline's
    // plane, one on the face's edge on the face's plane: the mesh has no gap at either end
    expect(r.faces.length).toBeGreaterThan(0)
    let onRim = 0
    let onCap = 0
    for (const f of r.faces) {
      expect(f.src).toHaveLength(6)
      expect(f.dst).toHaveLength(6)
      for (let i = 0; i < 6; i += 2) {
        const [x, y] = [f.src![i]!, f.src![i + 1]!]
        const edge = Math.min(x, y, W - x, H - y)
        const want =
          edge < 0.01
            ? projectPlanePoint(p.matrix, x, y)
            : Math.abs(edge - bw) < 0.01
              ? projectPlanePoint(r.cap!.plane, x, y)
              : null
        if (!want) continue
        if (edge < 0.01) onRim++
        else onCap++
        expect(Math.hypot(f.dst[i]! - want[0], f.dst[i + 1]! - want[1])).toBeLessThan(0.05)
      }
    }
    expect(onRim).toBeGreaterThan(4)
    expect(onCap).toBeGreaterThan(4)
    // the drawing reaches the raised face
    for (let i = 0; i < cap.length; i += 2) {
      expect(cap[i]!).toBeGreaterThanOrEqual(p.bounds.x - 0.01)
      expect(cap[i]!).toBeLessThanOrEqual(p.bounds.x + p.bounds.w + 0.01)
      expect(cap[i + 1]!).toBeGreaterThanOrEqual(p.bounds.y - 0.01)
      expect(cap[i + 1]!).toBeLessThanOrEqual(p.bounds.y + p.bounds.h + 0.01)
    }
  })

  it('a perspective camera gives the face a plane with a perspective row; seen from behind there is no mesh', () => {
    const front = project({ cameraPreset: 'perspectiveRelaxed', bevelTop: BEVEL })!.projection!
    expect(front.relief!.cap!.plane[8]).toBe(1)
    expect(Math.abs(front.relief!.cap!.plane[7]!)).toBeGreaterThan(0)
    const back = project({
      cameraPreset: 'orthographicFront',
      cameraRot: { lat: 0, lon: 170 * 60000, rev: 0 },
      bevelTop: BEVEL,
    })?.projection
    expect(back?.relief).toBeUndefined()
  })

  it('the bands of the vector drawing are still there beside the mesh', () => {
    const p = project({ cameraPreset: 'isometricTopUp', bevelTop: BEVEL })!.projection!
    expect(p.veils.length).toBeGreaterThan(0)
    expect(p.veils.every((v) => v.veil)).toBe(true)
  })
})
