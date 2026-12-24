/**
 * One light rule for faces, walls and bevel strips, held to PowerPoint's renderings of a
 * 4472C4 rectangle: luminance as a multiple of its straight-on bevelled face (117 of 255).
 */
import { describe, expect, it } from 'vitest'
import {
  buildBevelFaces,
  buildExtrusion,
  ellipseRing,
  extrusionFrontFace,
  extrusionShadowCaster,
  isSheerColor,
  roundRectRing,
  wireframeOutline,
} from '../src/scene3d'

const W = 384
const H = 288
const FACE = 117
const lum = (c: string) =>
  (0.299 * parseInt(c.slice(1, 3), 16) +
    0.587 * parseInt(c.slice(3, 5), 16) +
    0.114 * parseInt(c.slice(5, 7), 16)) /
  FACE

function box(cameraPreset: string, material?: string) {
  const faces = buildExtrusion({
    rings: [[0, 0, W, 0, W, H, 0, H]],
    w: W,
    h: H,
    depthPx: 48,
    zPx: 0,
    scene: { cameraPreset, lightRig: 'threePt', lightDir: 't', material } as never,
    frontColor: '#4472C4',
    sideColor: '#4472C4',
  })!.faces
  const front = extrusionFrontFace(faces) ?? faces.at(-1)!
  return {
    face: lum(front.color),
    walls: faces
      .filter((f) => f !== front)
      .map((f) => lum(f.color))
      .sort((a, b) => a - b),
  }
}

describe('a rectangle of 36 pt depth under a camera', () => {
  // camera, PowerPoint's face, PowerPoint's two walls from the darker one
  it.each([
    ['isometricLeftDown', 0.97, [0.12, 0.69]],
    ['isometricRightUp', 1.1, [0.69, 0.93]],
    ['isometricTopUp', 0.98, [0.55, 0.92]],
    ['isometricBottomDown', 1.1, [0.69, 0.92]],
    ['isometricOffAxis1Right', 1.0, [0.69, 1.0]],
    ['isometricOffAxis1Top', 0.99, [0.55, 0.94]],
    ['isometricOffAxis2Top', 1.25, [0.11, 1.07]],
    ['obliqueTopLeft', 0.97, [0.69, 0.86]],
    ['obliqueBottomRight', 1.2, [0.11, 1.23]],
  ] as const)('%s', (camera, face, walls) => {
    const ours = box(camera)
    expect(Math.abs(ours.face - face)).toBeLessThan(0.04)
    expect(ours.walls).toHaveLength(2)
    walls.forEach((v, i) => expect(Math.abs(ours.walls[i]! - v)).toBeLessThan(0.05))
  })

  it('perspectiveRelaxed turns the key light to the eye: the face is half again as light', () => {
    // PowerPoint: 1.46
    expect(Math.abs(box('perspectiveRelaxed').face - 1.46)).toBeLessThan(0.06)
  })

  it('matte, warmMatte and plastic are lit as the default material is', () => {
    const plain = box('isometricLeftDown')
    for (const material of ['matte', 'warmMatte', 'plastic'])
      expect(box('isometricLeftDown', material)).toEqual(plain)
  })

  it('flat is one tone on the face and both walls; dkEdge is a fifth darker', () => {
    const flat = box('isometricLeftDown', 'flat')
    // PowerPoint: 0.91 on all three
    expect(Math.abs(flat.face - 0.91)).toBeLessThan(0.02)
    expect(flat.walls).toEqual([flat.face, flat.face])
    // PowerPoint: face 0.80, top wall 0.56
    const dark = box('isometricLeftDown', 'dkEdge')
    expect(Math.abs(dark.face - 0.8)).toBeLessThan(0.04)
    expect(Math.abs(dark.walls[1]! - 0.56)).toBeLessThan(0.04)
  })
})

describe('powder, translucentPowder and clear under isometricLeftDown', () => {
  // as PowerPoint's export shows them: over a white page
  const overWhite = (c: string) => {
    const a = c.length === 9 ? parseInt(c.slice(7), 16) / 255 : 1
    return a * lum(c) + ((1 - a) * 255) / FACE
  }
  const seen = (material: string) => {
    const faces = buildExtrusion({
      rings: [[0, 0, W, 0, W, H, 0, H]],
      w: W,
      h: H,
      depthPx: 48,
      zPx: 0,
      scene: { cameraPreset: 'isometricLeftDown', lightRig: 'threePt', material } as never,
      frontColor: '#4472C4',
      sideColor: '#4472C4',
    })!.faces
    return faces.map((f) => overWhite(f.color)).sort((a, b) => a - b)
  }

  // material, PowerPoint's right wall, top wall and face
  it.each([
    ['powder', [0.64, 1.34, 1.76]],
    ['translucentPowder', [1.59, 1.7, 1.82]],
    ['clear', [1.19, 1.46, 1.6]],
  ] as const)('%s', (material, ppt) => {
    const ours = seen(material)
    expect(ours).toHaveLength(3)
    ppt.forEach((v, i) => expect(Math.abs(ours[i]! - v)).toBeLessThan(0.08))
  })

  const alphaOfColor = (c: string) => (c.length === 9 ? parseInt(c.slice(7), 16) / 255 : 1)
  const tilted = (material: string, cameraPreset = 'isometricLeftDown') =>
    buildExtrusion({
      rings: [[0, 0, W, 0, W, H, 0, H]],
      w: W,
      h: H,
      depthPx: 48,
      zPx: 0,
      scene: { cameraPreset, lightRig: 'threePt', material } as never,
      frontColor: '#4472C4',
      sideColor: '#4472C4',
    })!.faces
  const straightOn = (material: string) =>
    buildBevelFaces({
      rings: [[0, 0, W, 0, W, H, 0, H]],
      w: W,
      h: H,
      scene: {
        cameraPreset: 'orthographicFront',
        lightRig: 'threePt',
        lightDir: 't',
        material,
        bevelTop: { wEmu: 381000, hEmu: 381000, preset: 'cross' },
      } as never,
      frontColor: '#4472C4',
      bevelPx: 40,
    })!.faces

  it('powder hides what is behind it; clear and translucentPowder let it through', () => {
    expect(tilted('powder').some((f) => isSheerColor(f.color))).toBe(false)
    expect(straightOn('powder').some((f) => isSheerColor(f.color))).toBe(false)
    // PowerPoint's face laid over a second layer of itself: clear hides 0.47 of it under an
    // isometric camera, translucentPowder 0.4 (CFDEFA over white, 354461 over black)
    for (const f of tilted('clear'))
      expect(Math.abs(alphaOfColor(f.color) - 0.48)).toBeLessThan(0.02)
    for (const f of tilted('translucentPowder'))
      expect(Math.abs(alphaOfColor(f.color) - 0.4)).toBeLessThan(0.02)
  })

  it('clear is the default colour, the more see-through the more it faces the eye', () => {
    const plain = straightOn(undefined as never).at(-1)!.color
    const face = straightOn('clear').at(-1)!.color
    expect(face.slice(0, 7)).toBe(plain)
    // PowerPoint straight on: ECF0FA over white, a tenth of 4A7ACF
    expect(Math.abs(alphaOfColor(face) - 0.11)).toBeLessThan(0.02)
    const strips = straightOn('clear').slice(0, -1)
    expect(strips.every((f) => alphaOfColor(f.color) >= alphaOfColor(face))).toBe(true)
    expect(strips.some((f) => alphaOfColor(f.color) > 0.9)).toBe(true)
  })

  it('translucentPowder: its coat is lighter the nearer a light is mirrored to the eye', () => {
    // PowerPoint: right wall B8BABE, top wall BCC8DC, face C5D7F3; face under isometricTopUp CFDEFA
    const ours = seen('translucentPowder')
    ;[1.59, 1.7, 1.82].forEach((v, i) => expect(Math.abs(ours[i]! - v)).toBeLessThan(0.04))
    const top = extrusionFrontFace(tilted('translucentPowder', 'isometricTopUp'))!
    expect(Math.abs(overWhite(top.color) - 1.89)).toBeLessThan(0.03)
  })

  it('translucentPowder on a plane with no bevel and no depth is a little darker', () => {
    // PowerPoint under isometricTopUp: C3D6F7 flat, CFDEFA with a bevel or depth
    const flat = buildExtrusion({
      rings: [[0, 0, W, 0, W, H, 0, H]],
      w: W,
      h: H,
      depthPx: 0,
      zPx: 0,
      scene: {
        cameraPreset: 'isometricTopUp',
        lightRig: 'threePt',
        material: 'translucentPowder',
      } as never,
      frontColor: '#4472C4',
      sideColor: '#4472C4',
    })!.faces
    expect(Math.abs(overWhite(extrusionFrontFace(flat)!.color) - 1.8)).toBeLessThan(0.03)
    expect(Math.abs(alphaOfColor(extrusionFrontFace(flat)!.color) - 0.4)).toBeLessThan(0.02)
  })

  it('clear: where a bevel turns through a light the line is white, the face stays as it was', () => {
    const bevelled = (material?: string) =>
      buildExtrusion({
        rings: [[0, 0, W, 0, W, H, 0, H]],
        w: W,
        h: H,
        depthPx: 0,
        zPx: 0,
        scene: { cameraPreset: 'isometricTopUp', lightRig: 'threePt', material } as never,
        frontColor: '#4472C4',
        sideColor: '#4472C4',
        bevel: { wPx: 40, hPx: 40, preset: 'relaxedInset' },
      })!.faces
    const ends = (material?: string) =>
      bevelled(material).flatMap((f) => (f.blend ? [f.blend.from, f.blend.to] : [f.color]))
    // PowerPoint's rim: FEFEFE where the default material is 8EB8FE
    expect(ends('clear').some((c) => c.slice(0, 7) === '#ffffff' && isSheerColor(c))).toBe(true)
    expect(ends().some((c) => c.slice(0, 7) === '#ffffff')).toBe(false)
    const face = extrusionFrontFace(bevelled('clear'))!.color
    expect(face.slice(0, 7)).toBe(extrusionFrontFace(bevelled())!.color)
  })

  it('a clear strip laps under the next one only where it hides what is behind it', () => {
    const plain = straightOn(undefined as never).slice(0, -1)
    const strips = straightOn('clear').slice(0, -1)
    expect(strips.length).toBe(plain.length)
    const lapped = strips.filter((f, i) => f.path === plain[i]!.path)
    expect(lapped.length).toBeGreaterThan(0)
    expect(lapped.length).toBeLessThan(strips.length)
    strips.forEach((f, i) => expect(f.path === plain[i]!.path).toBe(alphaOfColor(f.color) >= 0.9))
  })

  // material, PowerPoint's face under isometricTopUp and straight on (thin bevels of
  // translucentPowder straight on have their own probe)
  it.each([
    ['powder', 1.83, 1.98],
    ['translucentPowder', 1.89, null],
    ['clear', 1.59, 2.05],
  ] as const)('%s: the face under isometricTopUp and straight on', (material, iso, front) => {
    const top = extrusionFrontFace(tilted(material, 'isometricTopUp'))!
    expect(Math.abs(overWhite(top.color) - iso)).toBeLessThan(0.06)
    if (front != null)
      expect(Math.abs(overWhite(straightOn(material).at(-1)!.color) - front)).toBeLessThan(0.04)
  })

  it('a see-through bevel has no face colour laid under its strips', () => {
    const under = (material?: string) => {
      const r = buildExtrusion({
        rings: [[0, 0, W, 0, W, H, 0, H]],
        w: W,
        h: H,
        depthPx: 0,
        zPx: 0,
        scene: { cameraPreset: 'isometricTopUp', lightRig: 'threePt', material } as never,
        frontColor: '#4472C4',
        sideColor: '#4472C4',
        bevel: { wPx: 8, hPx: 8, preset: 'circle' },
      })!
      return r.faces.filter((f) => f.path === r.shadowPath).length
    }
    expect(under()).toBe(1)
    expect(under('clear')).toBe(0)
  })

  it('its whole shadow is cast, by the fill, and only the shadow', () => {
    expect(isSheerColor('#4777cd7a')).toBe(true)
    expect(isSheerColor('#4777cd')).toBe(false)
    expect(isSheerColor('#4777cdff')).toBe(false)
    const cast = (material?: string, frontColor = '#4472C4', bevel = false) => {
      const input = {
        rings: [[0, 0, W, 0, W, H, 0, H]],
        w: W,
        h: H,
        scene: {
          cameraPreset: bevel ? 'orthographicFront' : 'isometricTopUp',
          lightRig: 'threePt',
          lightDir: 't',
          material,
          ...(bevel ? { bevelTop: { wEmu: 152400, hEmu: 152400, preset: 'circle' } } : {}),
        } as never,
        frontColor,
      }
      const r = bevel
        ? buildBevelFaces({ ...input, bevelPx: 16 })!
        : buildExtrusion({ ...input, depthPx: 48, zPx: 0, sideColor: frontColor })!
      return { r, caster: extrusionShadowCaster(r)! }
    }
    for (const bevel of [false, true]) {
      // PowerPoint: a black shadow is 010101 beside a clear or translucentPowder shape and the
      // face's own see-through tone over black under it; 808080 beside a fill half see-through
      for (const material of ['clear', 'translucentPowder']) {
        const { r, caster } = cast(material, '#4472C4', bevel)
        expect(caster).toEqual({ path: r.shadowPath, color: '#4472C4', alone: true })
        expect(cast(material, '#4472C480', bevel).caster.color).toBe('#4472C480')
      }
      // (under a camera the default material is drawn opaque whatever the fill)
      if (bevel) {
        const half = cast(undefined, '#4472C480', bevel)
        expect(half.caster.alone).toBe(true)
        expect(half.caster.color!.slice(7).toLowerCase()).toBe('80')
      }
      // under opaque faces the caster is the face's colour, drawn with its shadow
      const opaque = cast('powder', '#4472C4', bevel)
      expect(opaque.r.casterColor).toBeUndefined()
      expect(opaque.caster).toEqual({
        path: opaque.r.shadowPath,
        color: extrusionFrontFace(opaque.r.faces)!.color,
      })
    }
    // a face that keeps the shape's own fill casts with it
    const own = buildExtrusion({
      rings: [[0, 0, W, 0, W, H, 0, H]],
      w: W,
      h: H,
      depthPx: 48,
      zPx: 0,
      scene: { cameraPreset: 'isometricTopUp', lightRig: 'threePt' } as never,
      frontColor: '#4472C4',
      sideColor: '#4472C4',
      frontUsesFill: true,
    })!
    expect(extrusionShadowCaster(own)).toEqual({ path: own.shadowPath })
    expect(extrusionShadowCaster({ faces: [{ path: 'M 0 0 Z', color: 'transparent' }] })).toBe(
      undefined,
    )
  })
})

describe('where the shadow of a 3-D shape lies', () => {
  const points = (d: string) => (d.match(/-?\d+(?:\.\d+)?/g) ?? []).map(Number)
  const laid = (depthPx: number, extra: object = {}, material?: string) =>
    buildExtrusion({
      rings: [[0, 0, 480, 0, 480, 288, 0, 288]],
      w: 480,
      h: 288,
      depthPx,
      zPx: 0,
      scene: { cameraPreset: 'isometricTopUp', lightRig: 'threePt', material } as never,
      frontColor: '#4472C480',
      sideColor: '#4472C4',
      // 45 pt at 45 degrees, in px
      shadowOffset: { x: 42.43, y: 42.43 },
      ...extra,
    })!
  const moved = (r: ReturnType<typeof laid>, by: object = { shadowOffset: undefined }) => {
    const hung = points(laid(0, by).shadowPath!)
    const at = points(r.shadowPath!)
    return [at[0]! - hung[0]!, at[1]! - hung[1]!].map((v) => Math.round(v) + 0)
  }

  it('in the plane of its back, seen through the camera', () => {
    // PowerPoint under isometricTopUp: the shape moved 60 px right and 0 down; with 36 pt of
    // depth 39 px lower; under a 12 pt bevel at the bevel's foot
    expect(moved(laid(0))).toEqual([60, 0])
    expect(moved(laid(48))).toEqual([60, 39])
    const bevel = { bevel: { wPx: 16, hPx: 16, preset: 'circle' } }
    expect(moved(laid(0, bevel), { ...bevel, shadowOffset: undefined })).toEqual([60, 0])
    expect(moved(laid(0, bevel))).toEqual([60, 13])
    // a bottom bevel that ends below its full height: at the back face it draws, not deeper
    const foot = (preset: string) => moved(laid(0, { bevelBottom: { wPx: 16, hPx: 48, preset } }))
    expect(foot('circle')).toEqual([60, 39])
    expect(foot('relaxedInset')[1]).toBeLessThan(39)
    const flat = laid(0)
    expect(points(flat.shadowPath!).length).toBe(8)
    expect(flat.shadowPlaced).toBe(true)
  })

  it('is cast by the fill, alone and with no further offset, in every material', () => {
    for (const material of [undefined, 'powder', 'clear']) {
      const r = laid(48, {}, material)
      expect(extrusionShadowCaster(r)).toEqual({
        path: r.shadowPath,
        color: '#4472C480',
        alone: true,
        placed: true,
        blurScale: r.shadowBlurScale,
      })
      // blurred in the shape's plane, which the camera sees at a slant
      expect(r.shadowBlurScale).toBeGreaterThan(0.5)
      expect(r.shadowBlurScale).toBeLessThan(1)
    }
    const own = laid(48, { frontUsesFill: true })
    expect(extrusionShadowCaster(own)!.placed).toBe(true)
    // with no offset given the shadow hangs on the front outline, as a picture's does
    const hung = laid(48, { shadowOffset: undefined })
    expect(hung.shadowPlaced).toBeUndefined()
    expect(extrusionShadowCaster(hung)!.placed).toBeUndefined()
  })
})

describe('a see-through fill in a material, straight on', () => {
  const over = (c: string, bg = 255) => {
    const a = c.length === 9 ? parseInt(c.slice(7), 16) / 255 : 1
    return [1, 3, 5].map((i) => Math.round(parseInt(c.slice(i, i + 2), 16) * a + bg * (1 - a)))
  }
  const face = (material: string | undefined, frontColor: string) =>
    extrusionFrontFace(
      buildBevelFaces({
        rings: [[0, 0, W, 0, W, H, 0, H]],
        w: W,
        h: H,
        scene: {
          cameraPreset: 'orthographicFront',
          lightRig: 'threePt',
          lightDir: 't',
          material,
          bevelTop: { wEmu: 152400, hEmu: 152400, preset: 'circle' },
        } as never,
        frontColor,
        bevelPx: 16,
      })!.faces,
    )!.color
  const near = (got: number[], want: number[], by = 4) =>
    got.forEach((v, i) => expect(Math.abs(v - want[i]!)).toBeLessThanOrEqual(by))

  it('with a bevel translucentPowder and clear are as see-through as with an opaque fill', () => {
    // PowerPoint, a fill at 50 % over white: ABCDFE and ECF0FA, as at 100 %
    for (const material of ['translucentPowder', 'clear'])
      expect(face(material, '#4472C480')).toBe(face(material, '#4472C4'))
    near(over(face('translucentPowder', '#4472C480')), [0xab, 0xcd, 0xfe])
    near(over(face('clear', '#4472C480')), [0xec, 0xf0, 0xfa])
  })

  it('with a bevel powder is three quarters opaque, the default half', () => {
    // PowerPoint over white / over 808080: ECFDFE / CCDDDD; the default A6BEE9
    const powder = face('powder', '#4472C480')
    expect(parseInt(powder.slice(7), 16)).toBe(192)
    near(over(powder), [0xec, 0xfd, 0xfe])
    near(over(powder, 128), [0xcc, 0xdd, 0xdd])
    expect(face(undefined, '#4472C480').slice(7)).toBe('80')
    near(over(face(undefined, '#4472C480')), [0xa6, 0xbe, 0xe9])
    expect(isSheerColor(face('powder', '#4472C4'))).toBe(false)
  })
})

describe('strips of a curved bevel are lit smoothly', () => {
  const bands = (preset: string, bevelPx = 40) =>
    buildBevelFaces({
      rings: [[0, 0, W, 0, W, H, 0, H]],
      w: W,
      h: H,
      scene: {
        cameraPreset: 'orthographicFront',
        lightRig: 'threePt',
        lightDir: 't',
        bevelTop: { wEmu: 381000, hEmu: 381000, preset },
      } as never,
      frontColor: '#4472C4',
      bevelPx,
    })!.faces
  // the strips of one edge, from the outline in (edges come top, right, bottom, left per ring)
  const edge = (preset: string, side: number) => {
    const faces = bands(preset)
    return faces.slice(0, -1).filter((_, i) => i % 4 === side)
  }

  it('circle: each strip runs from its outer colour to its inner one, the last into the face', () => {
    const faces = bands('circle')
    const top = edge('circle', 0)
    expect(top.length).toBeGreaterThan(3)
    for (let k = 1; k < top.length; k++) expect(top[k]!.blend!.from).toBe(top[k - 1]!.blend!.to)
    expect(top.at(-1)!.blend!.to).toBe(faces.at(-1)!.color)
    // across the strip: straight down from the top edge
    const [x0, y0, x1, y1] = top[1]!.blend!.axis
    expect(x1).toBeCloseTo(x0!, 1)
    expect(y1!).toBeGreaterThan(y0!)
  })

  it('angle: one flat chamfer with a crease against the face', () => {
    for (const f of bands('angle')) expect(f.blend).toBeUndefined()
  })

  it('slope: the wall at the outline is one tone; the rim is level; the inner fall ends steep', () => {
    // PowerPoint's left band, a pixel a step: 78 x5, round up to 117 x7, round over to 17 x5
    const left = edge('slope', 3)
    expect(left[0]!.blend).toBeUndefined()
    expect(Math.abs(lum(left[0]!.color) - 78 / FACE)).toBeLessThan(0.05)
    const level = left.find((f) => Math.abs(lum(f.color) - 1) < 0.03)
    expect(level).toBeDefined()
    const dark = left.filter((f) => !f.blend && lum(f.color) < 0.25)
    expect(dark).toHaveLength(1)
    expect(left.indexOf(dark[0]!)).toBeGreaterThan(left.indexOf(level!))
  })

  it('divot: a round shoulder, a level channel inside it and a rounded step up to the face', () => {
    // PowerPoint's left band: the shoulder ends at 0.54 of the width, the channel is the
    // face's tone to 0.85, a dark line, then the round of the step
    const faces = bands('divot')
    const left = edge('divot', 3)
    const face = lum(faces.at(-1)!.color)
    const xs = (f: (typeof left)[number]) =>
      f.path
        .match(/-?[\d.]+/g)!
        .map(Number)
        .filter((_, i) => i % 2 === 0)
    const channel = left.find((f) => !f.blend && Math.abs(lum(f.color) - face) < 0.01)!
    expect(channel).toBeDefined()
    expect(Math.min(...xs(channel))).toBeCloseTo(0.55 * 40, 0)
    expect(Math.max(...xs(channel))).toBeGreaterThan(0.85 * 40 - 0.5)
    const k = left.indexOf(channel)
    // its walls are upright: straight on they are a line, darker than the channel
    expect(lum(left[k + 1]!.color)).toBeLessThan(face - 0.2)
    expect(Math.max(...xs(left[k + 1]!)) - Math.min(...xs(left[k + 1]!))).toBeLessThan(2)
  })

  it('cross: the inner step straight on is two quarter turns with hardly a wall between', () => {
    // PowerPoint's right step: 0.87 0.71 0.45 0.21 0.47 0.71 0.86 across seven pixels
    const right = edge('cross', 1)
    const dark = right.map((f) => lum(f.color) < 0.3).lastIndexOf(true)
    expect(dark).toBeGreaterThan(4)
    const across = (f: (typeof right)[number]) => {
      const xs = (f.path.match(/-?\d+(\.\d+)?/g) ?? []).map(Number).filter((_, i) => i % 2 === 0)
      return Math.max(...xs) - Math.min(...xs)
    }
    // (each strip is drawn a pixel under the next)
    expect(across(right[dark]!)).toBeLessThan(2)
    const turn = (from: number) =>
      right.slice(from, from + 4).reduce((sum, f) => sum + across(f) - 1, 0)
    expect(turn(dark - 4)).toBeGreaterThan(2)
    expect(turn(dark + 1)).toBeGreaterThan(2)
    expect(right.slice(dark - 4, dark + 5).filter((f) => f.blend).length).toBeGreaterThanOrEqual(7)
  })

  it('cross: two upright steps with rounded edges and a level ledge between them', () => {
    const face = lum(bands('cross').at(-1)!.color)
    const tones = (side: number) => edge('cross', side).map((f) => lum(f.color))
    const ends = (side: number) =>
      edge('cross', side).flatMap((f) => (f.blend ? [lum(f.blend.from), lum(f.blend.to)] : []))
    // the ledge: a strip as light as the face, flat
    expect(edge('cross', 0).some((f) => !f.blend && Math.abs(lum(f.color) - face) < 0.01)).toBe(
      true,
    )
    // PowerPoint, 30 pt on a 6 x 4 in rectangle: on the top edge the rounds flash to 1.43
    // of the face; the right riser falls to 0.21; the bottom one's rounds are 0.72
    expect(Math.max(...ends(0))).toBeGreaterThan(1.3)
    expect(Math.abs(Math.min(...tones(1)) - 0.21)).toBeLessThan(0.08)
    expect(Math.min(...tones(2))).toBeLessThan(0.8)
    expect(Math.min(...tones(2))).toBeGreaterThan(0.4)
  })

  it('a tilted bevel blends along the projected strip', () => {
    const r = buildExtrusion({
      rings: [[0, 0, W, 0, W, H, 0, H]],
      w: W,
      h: H,
      depthPx: 0,
      zPx: 0,
      scene: { cameraPreset: 'isometricTopUp', lightRig: 'threePt' } as never,
      frontColor: '#4472C4',
      sideColor: '#4472C4',
      bevel: { wPx: 40, hPx: 40, preset: 'circle' },
    })!
    const blended = r.faces.filter((f) => f.blend)
    expect(blended.length).toBeGreaterThan(8)
    const front = extrusionFrontFace(r.faces)!
    expect(blended.some((f) => f.blend!.to === front.color)).toBe(true)
    const walls = buildExtrusion({
      rings: [[0, 0, W, 0, W, H, 0, H]],
      w: W,
      h: H,
      depthPx: 48,
      zPx: 0,
      scene: { cameraPreset: 'isometricTopUp', lightRig: 'threePt' } as never,
      frontColor: '#4472C4',
      sideColor: '#4472C4',
    })!
    expect(walls.faces.some((f) => f.blend)).toBe(false)
  })
})

describe('a bevel or wall along a curved outline is shaded round the curve', () => {
  const R = 48
  const scene = {
    cameraPreset: 'orthographicFront',
    lightRig: 'threePt',
    lightDir: 't',
    bevelTop: { wEmu: 304800, hEmu: 304800, preset: 'angle' },
  } as never
  const bands = (ring: number[]) =>
    buildBevelFaces({
      rings: [ring],
      w: W,
      h: H,
      scene,
      frontColor: '#4472C4',
      bevelPx: 32,
    })!.faces.slice(0, -1)

  it('rounded rectangle: a corner turns in steps of a few degrees, the straight sides stay one tone', () => {
    const ring = roundRectRing(W, H, R)
    const round = bands(ring)
    // 24 edges round the four corners, each cut in three
    expect(round.length).toBeGreaterThanOrEqual(4 + 24 * 3)
    const tones = round.map((f) => lum(f.color))
    const steps = tones.map((t, i) => Math.abs(t - tones[(i + 1) % tones.length]!))
    // PowerPoint shades the corner without a visible step; one edge a tone used to jump 0.2
    expect(Math.max(...steps)).toBeLessThan(0.1)
    const square = bands([0, 0, W, 0, W, H, 0, H]).map((f) => f.color)
    for (const c of square) expect(round.some((f) => f.color === c)).toBe(true)
  })

  it('pieces of one curve run a little under the next; a sharp corner is left as it is', () => {
    const xs = (path: string) => path.match(/-?[\d.]+/g)!.map(Number)
    const round = bands(roundRectRing(W, H, R)).map((f) => xs(f.path))
    const joins = round.filter((p, i) => {
      const next = round[(i + 1) % round.length]!
      return Math.hypot(p[2]! - next[0]!, p[3]! - next[1]!) > 0.5
    })
    expect(joins.length).toBeGreaterThan(24)
    const square = bands([0, 0, W, 0, W, H, 0, H]).map((f) => xs(f.path))
    expect(square.map((p) => p.slice(0, 4))).toEqual([
      [0, 0, W, 0],
      [W, 0, W, H],
      [W, H, 0, H],
      [0, H, 0, 0],
    ])
  })

  it('ellipse under a camera: the wall is cut finer than the outline and lit evenly round it', () => {
    const faces = buildExtrusion({
      rings: [ellipseRing(W, H)],
      w: W,
      h: H,
      depthPx: 48,
      zPx: 0,
      scene: { cameraPreset: 'isometricTopUp', lightRig: 'threePt', lightDir: 't' } as never,
      frontColor: '#4472C4',
      sideColor: '#4472C4',
    })!.faces
    const walls = faces.slice(0, -1)
    expect(walls.length).toBeGreaterThan(40)
    const tones = [...new Set(walls.map((f) => f.color))]
    expect(tones.length).toBeGreaterThan(30)
  })

  it('a see-through piece of a curved wall laps only where its colour hides what is behind it', () => {
    const walls = (material?: string) =>
      buildExtrusion({
        rings: [ellipseRing(W, H)],
        w: W,
        h: H,
        depthPx: 48,
        zPx: 0,
        scene: {
          cameraPreset: 'isometricTopUp',
          lightRig: 'threePt',
          lightDir: 't',
          material,
        } as never,
        frontColor: '#4472C4',
        sideColor: '#4472C4',
      })!.faces.slice(0, -1)
    const hides = (c: string) => (c.length === 9 ? parseInt(c.slice(7), 16) / 255 : 1) >= 0.9
    const plain = walls()
    for (const material of ['clear', 'translucentPowder']) {
      const sheer = walls(material)
      expect(sheer.length).toBe(plain.length)
      const lapped = sheer.map((f, i) => f.path === plain[i]!.path)
      sheer.forEach((f, i) =>
        expect(lapped[i]).toBe(
          [f.color, f.blend?.from ?? f.color, f.blend?.to ?? f.color].every(hides),
        ),
      )
      if (material === 'clear') expect(lapped.some(Boolean) && !lapped.every(Boolean)).toBe(true)
    }
  })

  it('a bitmap keeps one strip an edge: each carries a piece of the picture', () => {
    const ring = roundRectRing(W, H, R)
    const r = buildBevelFaces({
      rings: [ring],
      w: W,
      h: H,
      scene,
      frontColor: '#4472C4',
      bevelPx: 32,
      texture: true,
    })!
    expect(r.relief!.faces).toHaveLength(ring.length / 2)
  })
})

describe('a straight-on bevel', () => {
  const outerStrips = (lightRig: string) => {
    const faces = buildBevelFaces({
      rings: [[0, 0, W, 0, W, H, 0, H]],
      w: W,
      h: H,
      scene: {
        cameraPreset: 'orthographicFront',
        lightRig,
        lightDir: 't',
        bevelTop: { wEmu: 381000, hEmu: 381000, preset: 'slope' },
      } as never,
      frontColor: '#4472C4',
      bevelPx: 40,
    })!.faces
    // the first four faces are the wall at the outline: top, right, bottom, left of the ring
    return { face: lum(faces.at(-1)!.color), wall: faces.slice(0, 4).map((f) => lum(f.color)) }
  }

  it('threePt: the wall at the outline is lit from behind on its lower edge', () => {
    const { face, wall } = outerStrips('threePt')
    expect(Math.abs(face - 1)).toBeLessThan(0.02)
    // PowerPoint: top 0.81, right 0.15, bottom 1.17, left 0.67
    ;[0.81, 0.15, 1.17, 0.67].forEach((v, i) => expect(Math.abs(wall[i]! - v)).toBeLessThan(0.07))
  })

  it('soft: the face is close to the fill', () => {
    // PowerPoint: 0.92
    expect(Math.abs(outerStrips('soft').face - 0.92)).toBeLessThan(0.03)
  })
})

describe('powder and the wireframe as PowerPoint draws them', () => {
  const RECT = [[0, 0, W, 0, W, H, 0, H]]
  const rgb = (c: string) => [1, 3, 5].map((i) => parseInt(c.slice(i, i + 2), 16))
  const near = (c: string, want: string, by: number) =>
    rgb(c).forEach((v, i) => expect(Math.abs(v - rgb(want)[i]!)).toBeLessThanOrEqual(by))

  const bevelledFace = (lightRig: string) =>
    buildBevelFaces({
      rings: RECT,
      w: W,
      h: H,
      scene: {
        cameraPreset: 'orthographicFront',
        lightRig,
        lightDir: 't',
        material: 'powder',
        bevelTop: { wEmu: 127000, hEmu: 25400, preset: 'softRound' },
      } as never,
      frontColor: '#4472C4',
      bevelPx: 13.3,
    })!.faces.at(-1)!.color

  it('powder inside a bevel follows the rig', () => {
    near(bevelledFace('threePt'), '#D5EDFE', 4)
    near(bevelledFace('glow'), '#A4BAE4', 4)
    near(bevelledFace('chilly'), '#A2B8EE', 4)
    near(bevelledFace('freezing'), '#6E8CC8', 4)
    near(bevelledFace('sunset'), '#8D7F79', 5)
  })

  it('powder on a plane with no bevel and no depth is the default under a small highlight', () => {
    const plane = (material?: string) =>
      buildExtrusion({
        rings: RECT,
        w: W,
        h: H,
        depthPx: 0,
        zPx: 0,
        scene: {
          cameraPreset: 'isometricTopUp',
          lightRig: 'threePt',
          lightDir: 't',
          material,
        } as never,
        frontColor: '#4472C4',
        sideColor: '#4472C4',
      })!.faces.at(-1)!.color
    near(plane('powder'), '#5383D7', 3)
    near(plane(), '#4777CC', 3)
  })

  it('a wireframe with depth is drawn in black lines a quarter point wide', () => {
    const ext = buildExtrusion({
      rings: RECT,
      w: W,
      h: H,
      depthPx: 48,
      zPx: 0,
      scene: { cameraPreset: 'isometricLeftDown', material: 'legacyWireframe' } as never,
      frontColor: '#4472C4',
      sideColor: '#4472C4',
      hairlinePx: 1 / 3,
    })!
    for (const f of ext.faces) {
      expect(f.color).toBe('transparent')
      expect(f.stroke).toBe('#000000')
      expect(f.strokeWidthPx).toBeCloseTo(1 / 3)
    }
  })

  it('a tilted wireframe with no depth draws its outline once', () => {
    const ext = buildExtrusion({
      rings: RECT,
      w: W,
      h: H,
      depthPx: 0,
      zPx: 0,
      scene: { cameraPreset: 'isometricTopUp', material: 'legacyWireframe' } as never,
      frontColor: '#4472C4',
      sideColor: '#4472C4',
    })!
    expect(new Set(ext.faces.map((f) => f.path)).size).toBe(ext.faces.length)
  })

  it('a wireframe straight on has no face and casts its whole shadow', () => {
    const ext = wireframeOutline('M 0 0 L 10 0 L 10 10 Z', '#4472C4', { hairlinePx: 1 / 3 })
    expect(ext.faces[0]!.color).toBe('#4472c400')
    expect(ext.faces[1]).toMatchObject({ color: 'transparent', stroke: '#000000' })
    expect(extrusionShadowCaster(ext)).toEqual({
      path: ext.shadowPath,
      color: '#4472C4',
      alone: true,
    })
    // the shape's own line is kept, however fine
    const lined = wireframeOutline('M 0 0 Z', '#4472C4', {
      strokeColor: '#FF0000',
      strokeWidthPx: 0.5,
    })
    expect(lined.faces[1]).toMatchObject({ stroke: '#FF0000', strokeWidthPx: 0.5 })
  })
})
