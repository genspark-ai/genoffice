import { describe, expect, it } from 'vitest'
import {
  aspectCrop,
  contentCrop,
  cropEdit,
  cropPicture,
  cropPictures,
  fillOrFitCrop,
  mergeEffects,
  pictureNode,
  pictureTargets,
} from '../src/renderer/picture-format-actions'
import { compressPlan } from '../src/main/picture-compress'
import type { PictureRenderNode, RenderNode, RenderSlide } from '@genoffice/pptx-render'
import type { ActionCtx } from '../src/renderer/action-context'

const pic = (id: string, extra: object = {}) =>
  ({
    id: `r_${id}`,
    sourceId: id,
    type: 'picture',
    box: { x: 0, y: 0, w: 100, h: 50 },
    ...extra,
  }) as unknown as RenderNode
const group = (id: string, children: RenderNode[]) =>
  ({
    id: `r_${id}`,
    sourceId: id,
    type: 'group',
    box: { x: 0, y: 0, w: 1, h: 1 },
    children,
  }) as unknown as RenderNode

describe('what a Picture Format pick reaches', () => {
  const nodes = [
    pic('p1'),
    group('g1', [pic('p2'), group('g2', [pic('p3'), pic('m1', { model3d: {} })])]),
    { id: 'r_s1', sourceId: 's1', type: 'shape', box: {} } as unknown as RenderNode,
  ]
  const slide = { nodes } as unknown as RenderSlide
  const findNodeCtx = (id: string) => {
    const node = nodes.find((n) => n.sourceId === id)
    return node ? { node } : null
  }

  it('every selected picture, and the pictures inside a selected group at any depth, not a 3D model', () => {
    expect(pictureTargets({ selectedIds: ['p1', 's1', 'g1'], findNodeCtx })).toEqual([
      { sourceId: 'p1' },
      { sourceId: 'p2', groupId: 'g1' },
      { sourceId: 'p3', groupId: 'g1' },
    ])
  })

  it('finds the node of a target inside nested groups', () => {
    expect(pictureNode(slide, { sourceId: 'p3', groupId: 'g1' })?.sourceId).toBe('p3')
    expect(pictureNode(slide, { sourceId: 'p1' })?.sourceId).toBe('p1')
    expect(pictureNode(slide, { sourceId: 's1' })).toBeNull()
  })

  it("an effect pick keeps the picture's other effects, and None takes the artistic effect out", () => {
    const now = { saturation: 2, artistic: { name: 'artisticBlur' as const } }
    expect(mergeEffects(now, { colorTemp: 4700 })).toEqual({ ...now, colorTemp: 4700 })
    expect(mergeEffects(now, { artistic: null })).toEqual({ saturation: 2 })
    expect(mergeEffects(null, { saturation: 0 })).toEqual({ saturation: 0 })
  })
})

describe('crop commands', () => {
  it('Aspect Ratio keeps the largest centred part of the frame and adds to a crop already there', () => {
    const square = aspectCrop({ x: 10, y: 20, w: 200, h: 100 }, undefined, 1)
    expect(square.box).toEqual({ x: 60, y: 20, w: 100, h: 100 })
    expect(square.srcRect).toEqual({ l: 0.25, r: 0.25, t: 0, b: 0 })
    const tall = aspectCrop({ x: 0, y: 0, w: 100, h: 100 }, { l: 0.2, t: 0, r: 0.2, b: 0 }, 1 / 2)
    expect(tall.box).toEqual({ x: 25, y: 0, w: 50, h: 100 })
    // half of the 60% still showing goes, a quarter of it from each side
    expect(tall.srcRect.l).toBeCloseTo(0.35)
    expect(tall.srcRect.r).toBeCloseTo(0.35)
    // a frame already at the ratio is left as it is
    expect(aspectCrop({ x: 0, y: 0, w: 160, h: 90 }, undefined, 16 / 9).srcRect).toEqual({
      l: 0,
      r: 0,
      t: 0,
      b: 0,
    })
  })

  it('Fill crops what overflows the frame; Fit leaves the frame empty beside the image', () => {
    // a 2:1 image in a square frame
    expect(fillOrFitCrop('fill', 2, 1)).toEqual({ l: 0.25, r: 0.25, t: 0, b: 0 })
    expect(fillOrFitCrop('fit', 2, 1)).toEqual({ l: 0, r: 0, t: -0.5, b: -0.5 })
    // a square image in a 2:1 frame
    expect(fillOrFitCrop('fill', 1, 2)).toEqual({ l: 0, r: 0, t: 0.25, b: 0.25 })
    expect(fillOrFitCrop('fit', 1, 2)).toEqual({ l: -0.5, r: -0.5, t: 0, b: 0 })
    expect(fillOrFitCrop('fill', 1.5, 1.5)).toEqual({ l: 0, r: 0, t: 0, b: 0 })
  })

  it('Auto Crop trims a plain or see-through border and leaves a picture without one alone', () => {
    const w = 10
    const h = 8
    const make = (bg: number[], fg: number[]) => {
      const px = new Uint8ClampedArray(w * h * 4)
      for (let y = 0; y < h; y++)
        for (let x = 0; x < w; x++)
          px.set(x >= 2 && x <= 6 && y >= 1 && y <= 5 ? fg : bg, (y * w + x) * 4)
      return px
    }
    const want = { l: 0.2, t: 0.125, r: 0.3, b: 0.25 }
    expect(contentCrop(make([255, 255, 255, 255], [10, 20, 30, 255]), w, h)).toEqual(want)
    expect(contentCrop(make([0, 0, 0, 0], [10, 20, 30, 255]), w, h)).toEqual(want)
    expect(contentCrop(make([9, 9, 9, 255], [9, 9, 9, 255]), w, h)).toBeNull()
    const busy = make([255, 255, 255, 255], [10, 20, 30, 255])
    busy.set([200, 0, 0, 255], 0)
    expect(contentCrop(busy, w, h)).toBeNull()
  })
})

describe('Compress Pictures', () => {
  const frame = { cx: 914400 * 4, cy: 914400 * 3 }

  it('scales a picture down to the chosen resolution for the size it shows at', () => {
    expect(compressPlan({ width: 4000, height: 3000 }, frame, undefined, 150, false)).toEqual({
      size: { width: 600, height: 450 },
    })
    // already at or under it: left alone
    expect(compressPlan({ width: 600, height: 450 }, frame, undefined, 150, false)).toBeNull()
    expect(compressPlan({ width: 4000, height: 3000 }, frame, undefined, null, false)).toBeNull()
  })

  it('deletes the cropped areas, and counts the resolution on what is left showing', () => {
    const srcRect = { l: 0.25, t: 0, r: 0.25, b: 0 }
    expect(compressPlan({ width: 4000, height: 3000 }, frame, srcRect, null, true)).toEqual({
      crop: { x: 1000, y: 0, width: 2000, height: 3000 },
      size: { width: 2000, height: 3000 },
    })
    // the frame is 4in wide and shows 2000px: 220 ppi asks for 880
    expect(compressPlan({ width: 4000, height: 3000 }, frame, srcRect, 220, true)).toEqual({
      crop: { x: 1000, y: 0, width: 2000, height: 3000 },
      size: { width: 880, height: 1320 },
    })
    // kept whole, the image keeps the share that is hidden
    expect(compressPlan({ width: 4000, height: 3000 }, frame, srcRect, 220, false)).toEqual({
      size: { width: 1760, height: 1320 },
    })
  })

  it('a picture stretched one way keeps the resolution its longer side needs', () => {
    // 4in x 6in frame over a 4000x3000 image: 150 ppi asks for 600 across but 900 down
    const tall = { cx: 914400 * 4, cy: 914400 * 6 }
    expect(compressPlan({ width: 4000, height: 3000 }, tall, undefined, 150, false)).toEqual({
      size: { width: 1200, height: 900 },
    })
  })

  it('the kept area never reaches past the image, whatever the rounding', () => {
    // half of 5 and half of 3 both round up
    const plan = compressPlan(
      { width: 5, height: 3 },
      frame,
      { l: 0.5, t: 0.5, r: 0, b: 0 },
      null,
      true,
    )!
    expect(plan.crop!.x + plan.crop!.width).toBeLessThanOrEqual(5)
    expect(plan.crop!.y + plan.crop!.height).toBeLessThanOrEqual(3)
  })

  it('a crop that reaches past the image (Fit) has nothing to delete', () => {
    const fit = { l: 0, t: -0.5, r: 0, b: -0.5 }
    expect(compressPlan({ width: 400, height: 300 }, frame, fit, null, true)).toBeNull()
  })
})

describe('crop commands on several pictures', () => {
  const wide = pic('a', { box: { x: 0, y: 0, w: 200, h: 100 } }) as PictureRenderNode
  const tall = pic('b', {
    box: { x: 300, y: 0, w: 100, h: 200 },
    srcRect: { l: 0.1, t: 0, r: 0.1, b: 0 },
  }) as PictureRenderNode
  const nodes = [wide, tall, pic('c', { locked: true }), group('g', [pic('d')])]
  const ctx = (selectedIds: string[], enteredGroupId: string | null = null) =>
    ({ slide: { nodes }, selectedIds, enteredGroupId }) as unknown as ActionCtx

  it('reach each selected picture on the slide itself that is not locked', () => {
    expect(cropPictures(ctx(['a', 'b', 'c', 'g'])).map((n) => n.sourceId)).toEqual(['a', 'b'])
  })

  it('reach a picture of the entered group, with its box in the group and the way from there to the slide', () => {
    const at = { x: 40, y: 60, w: 300, h: 200, rotationDeg: 0, flipH: false, flipV: false }
    const inGroup = [
      ...nodes.slice(0, 3),
      { ...group('g', [pic('d', { box: { x: 10, y: 20, w: 100, h: 50 } }), pic('e')]), box: at },
      { ...group('turned', [pic('f')]), box: { ...at, rotationDeg: 30 } },
    ] as RenderNode[]
    const entered = (selectedIds: string[], enteredGroupId: string) =>
      ({ slide: { nodes: inGroup }, selectedIds, enteredGroupId }) as unknown as ActionCtx
    const [d] = cropPictures(entered(['d'], 'g'))
    expect(d).toMatchObject({
      sourceId: 'd',
      groupId: 'g',
      box: { x: 10, y: 20, w: 100, h: 50 },
      via: [1, 0, 0, 1, 40, 60],
    })
    expect(cropPicture(entered(['d'], 'g'))).toMatchObject({ sourceId: 'd', groupId: 'g' })
    expect(cropPicture(entered(['d', 'e'], 'g'))).toBeNull()
    // a top-level id means nothing inside the group
    expect(cropPictures(entered(['a'], 'g'))).toEqual([])
    // a turned group: the way to the slide carries the turn about the group's centre
    const f = cropPicture(entered(['f'], 'turned'))!
    expect(f).toMatchObject({ sourceId: 'f', groupId: 'turned' })
    const [a, b, c, e] = f.via!
    expect(a).toBeCloseTo(Math.cos(Math.PI / 6), 9)
    expect(b).toBeCloseTo(0.5, 9)
    expect(c).toBeCloseTo(-0.5, 9)
    expect(e).toBeCloseTo(a, 9)
    // the group's centre stays where it is
    const [m4, m5] = [f.via![4], f.via![5]]
    expect(a * 150 + c * 100 + m4).toBeCloseTo(190, 9)
    expect(b * 150 + e * 100 + m5).toBeCloseTo(160, 9)
  })

  it('Aspect Ratio crops each picture about its own centre', () => {
    const cmd = { kind: 'aspect', w: 1, h: 1 } as const
    expect(cropEdit(wide, cmd, undefined)).toMatchObject({
      srcRect: { l: 0.25, r: 0.25, t: 0, b: 0 },
      box: { x: 50, y: 0, w: 100, h: 100 },
    })
    expect(cropEdit(tall, cmd, undefined)).toMatchObject({
      box: { x: 300, y: 50, w: 100, h: 100 },
    })
    // already square: nothing to send for this one
    const square = pic('s', { box: { x: 0, y: 0, w: 80, h: 80 } }) as PictureRenderNode
    expect(cropEdit(square, cmd, undefined)).toBeNull()
  })

  it('Fill and Fit work from each image, and wait for one that has not loaded', () => {
    const image = { width: 400, height: 400 }
    expect(cropEdit(wide, { kind: 'fill' }, image)?.srcRect).toEqual({
      l: 0,
      r: 0,
      t: 0.25,
      b: 0.25,
    })
    expect(cropEdit(wide, { kind: 'fit' }, image)?.srcRect).toEqual({
      l: -0.5,
      r: -0.5,
      t: 0,
      b: 0,
    })
    expect(cropEdit(wide, { kind: 'fill' }, undefined)).toBeNull()
  })

  it('Reset gives back the whole image of the cropped ones only', () => {
    expect(cropEdit(wide, { kind: 'reset' }, undefined)).toBeNull()
    expect(cropEdit(tall, { kind: 'reset' }, undefined)).toMatchObject({
      srcRect: null,
      box: { x: 287.5, y: 0, w: 125, h: 200 },
    })
  })
})
