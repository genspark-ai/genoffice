/** A picture under a 3-D camera in the two drawing backends: the canvas the Konva consumers share, and the SVG of the PDF export. */
import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  pictureProjection,
  type PictureRenderNode,
  type RenderSlide,
  type Scene3DProps,
} from '@genoffice/pptx-render'
import { drawnOverhang, renderSlideToSvg } from '../src/renderer/export-svg'
import { projectedPictureCanvas, projectionOverhang } from '../src/renderer/picture-projection'

const cutOut = { value: false }
vi.mock('../src/renderer/konva-adapter', async (original) => ({
  ...(await original<typeof import('../src/renderer/konva-adapter')>()),
  imageHasAlpha: () => cutOut.value,
}))

const W = 400
const H = 300
const BEVEL = { wEmu: 76200, hEmu: 76200, preset: 'circle' }

function picture(scene: Scene3DProps, extra: Partial<PictureRenderNode> = {}): PictureRenderNode {
  const stroke = extra.stroke
  const drawn = pictureProjection({
    scene,
    w: W,
    h: H,
    rings: [[0, 0, W, 0, W, H, 0, H]],
    scale: 1 / 9525,
    padPx: stroke ? stroke.widthPx / 2 : 0,
    ...(stroke ? { strokeColor: stroke.color } : {}),
  })
  return {
    id: 'r_p1',
    type: 'picture',
    sourceId: 'p1',
    box: {
      x: 100,
      y: 80,
      w: W,
      h: H,
      rotationDeg: 0,
      flipH: false,
      flipV: false,
      centerX: 300,
      centerY: 230,
    },
    dataUrl: 'data:image/png;base64,AAAA',
    scene3d: scene,
    ...(drawn?.projection ? { projection: drawn.projection } : {}),
    ...extra,
  }
}

const slide = (nodes: RenderSlide['nodes']): RenderSlide => ({
  widthPx: 960,
  heightPx: 540,
  scale: 1,
  background: { kind: 'solid', color: '#FFFFFF' },
  nodes,
})

describe('vector export of a 3-D picture', () => {
  const raster = () =>
    vi.fn(async () => ({ href: 'data:image/png;base64,RRRR', x: 0, y: 0, w: 10, h: 10 }))

  it('a parallel camera is the flat picture inside a matrix', async () => {
    const pic = picture({ cameraPreset: 'isometricTopUp' })
    const rasterize = raster()
    const { svg } = await renderSlideToSvg(slide([pic]), new Map(), { rasterizeNode: rasterize })
    expect(rasterize).not.toHaveBeenCalled()
    const m = pic.projection!.matrix
    const got = /<g transform="matrix\(([^)]+)\)">/.exec(svg)![1]!.split(' ').map(Number)
    ;[m[0], m[3], m[1], m[4], m[2], m[5]].forEach((v, i) => expect(got[i]).toBeCloseTo(v!, 2))
    // the node's own transform stays the flat frame's
    expect(svg).toContain('<g transform="translate(100 80)">')
  })

  it('walls go under the picture and bevel bands over it', async () => {
    const pic = picture({
      cameraPreset: 'isometricLeftDown',
      extrusionEmu: 457200,
      bevelTop: BEVEL,
    })
    const { svg } = await renderSlideToSvg(slide([pic]), new Map())
    const wall = svg.indexOf(`d="${pic.projection!.behind[0]!.path}"`)
    const flat = svg.indexOf('<g transform="matrix(')
    const veil = svg.indexOf(`d="${pic.projection!.veils[0]!.path}"`)
    expect(wall).toBeGreaterThan(0)
    expect(flat).toBeGreaterThan(wall)
    expect(veil).toBeGreaterThan(flat)
    expect(svg).toMatch(/fill="#(000000|FFFFFF)" fill-opacity="0?\.\d+"/)
  })

  it('a straight-on bevel keeps the picture in place under its bands', async () => {
    const pic = picture({ cameraPreset: 'orthographicFront', bevelTop: BEVEL })
    const { svg } = await renderSlideToSvg(slide([pic]), new Map())
    expect(svg).toContain('<g transform="matrix(1 0 0 1 0 0)">')
    expect(svg.match(/fill-opacity=/g)!.length).toBe(pic.projection!.veils.length)
  })

  it('a perspective camera goes to the raster fallback', async () => {
    const pic = picture({ cameraPreset: 'perspectiveRelaxed' })
    const rasterize = raster()
    const { svg } = await renderSlideToSvg(slide([pic]), new Map(), { rasterizeNode: rasterize })
    expect(rasterize).toHaveBeenCalledWith(pic)
    expect(svg).toContain('data:image/png;base64,RRRR')
    expect(svg).not.toContain('matrix(')
  })

  it('a bevelled picture goes to the raster fallback, which draws it on its lit surface', async () => {
    for (const cameraPreset of ['orthographicFront', 'isometricTopUp']) {
      const pic = picture({ cameraPreset, bevelTop: BEVEL })
      expect(pic.projection!.relief).toBeDefined()
      const rasterize = raster()
      const { svg } = await renderSlideToSvg(slide([pic]), new Map(), { rasterizeNode: rasterize })
      expect(rasterize).toHaveBeenCalledWith(pic)
      expect(svg).toContain('data:image/png;base64,RRRR')
      expect(svg).not.toContain('fill-opacity')
    }
  })

  it('a bevel over a cut-out picture goes to the raster fallback, where the bands keep to its pixels', async () => {
    const pic = picture({ cameraPreset: 'orthographicFront', bevelTop: BEVEL })
    const images = new Map([[pic.dataUrl!, { width: 8, height: 6 } as HTMLImageElement]])
    cutOut.value = true
    try {
      const rasterize = raster()
      const { svg } = await renderSlideToSvg(slide([pic]), images, { rasterizeNode: rasterize })
      expect(rasterize).toHaveBeenCalledWith(pic)
      expect(svg).not.toContain('fill-opacity')
    } finally {
      cutOut.value = false
    }
  })

  it('a translucent picture fades as one drawing: walls, picture and bands in one group', async () => {
    const pic = picture(
      { cameraPreset: 'isometricLeftDown', extrusionEmu: 457200, bevelTop: BEVEL },
      { opacity: 0.5 },
    )
    const { svg } = await renderSlideToSvg(slide([pic]), new Map())
    const group = /<g opacity="0.5">(.*)<\/g>/s.exec(svg)![1]!
    expect(group).toContain(`d="${pic.projection!.behind[0]!.path}"`)
    expect(group).toContain('<g transform="matrix(')
    const veil = pic.projection!.veils[0]!
    const own = parseInt(veil.color.slice(7, 9), 16) / 255
    const got = new RegExp(`d="${veil.path}"[^>]*fill-opacity="([\\d.]+)"`).exec(group)![1]
    expect(Number(got)).toBeCloseTo(own, 2)
    // nothing inside the group is faded a second time
    expect(group).not.toMatch(/ opacity="/)
    const opaque = await renderSlideToSvg(slide([{ ...pic, opacity: undefined }]), new Map())
    expect(opaque.svg).not.toContain('<g opacity')
  })

  it('the vector reflection of a picture under a camera takes its whole drawing', async () => {
    const reflection = { blurPx: 2, startAlpha: 0.3, endPos: 0.3, distPx: 1 }
    const pic = picture({ cameraPreset: 'isometricTopUp' }, { reflection })
    const reach = projectionOverhang(pic)
    expect(reach).toBeGreaterThan(10)
    const { svg } = await renderSlideToSvg(slide([pic]), new Map())
    const mask = /<mask [^>]*x="(-?[\d.]+)"[^>]*width="([\d.]+)"/.exec(svg)!
    expect(Number(mask[1])).toBeLessThanOrEqual(-reach)
    expect(Number(mask[2])).toBeGreaterThanOrEqual(W + 2 * reach)
  })

  it('the raster fallback reaches the fade of a reflection below the frame', () => {
    const reflection = { blurPx: 2, startAlpha: 0.3, endPos: 0.3, distPx: 1 }
    const plain = picture({ cameraPreset: 'perspectiveRelaxed' })
    const reflected = picture({ cameraPreset: 'perspectiveRelaxed' }, { reflection })
    expect(drawnOverhang(reflected)).toBeCloseTo(drawnOverhang(plain) + 1 + H * 0.3 + 2, 6)
    expect(projectionOverhang(reflected)).toBe(projectionOverhang(plain))
  })

  it('the raster fallback is told how far the drawing leaves the frame', () => {
    const flat = picture({ cameraPreset: 'orthographicFront' })
    expect(drawnOverhang(flat)).toBe(0)
    const deep = picture({ cameraPreset: 'obliqueTopRight', extrusionEmu: 914400 })
    expect(drawnOverhang(deep)).toBeGreaterThan(20)
    const group = { ...flat, id: 'g', type: 'group', children: [flat, deep] } as never
    expect(drawnOverhang(group)).toBe(drawnOverhang(deep))
  })
})

describe('canvas drawing of a 3-D picture', () => {
  interface Call {
    canvas: number
    op: string
    args: unknown[]
  }
  const calls: Call[] = []
  let canvases = 0
  const install = () => {
    calls.length = 0
    canvases = 0
    vi.stubGlobal(
      'Path2D',
      class {
        constructor(public d?: string) {}
      },
    )
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(function (
      this: HTMLCanvasElement & { __ctx?: unknown; __id?: number },
    ) {
      if (!this.__ctx) {
        const id = (this.__id = ++canvases)
        const state: Record<string, unknown> = {}
        this.__ctx = new Proxy(state, {
          get: (t, k: string) =>
            k in t
              ? t[k]
              : (...args: unknown[]) => {
                  calls.push({ canvas: id, op: k, args })
                  if (k !== 'createLinearGradient') return undefined
                  return {
                    addColorStop: (...stop: unknown[]) =>
                      void calls.push({ canvas: id, op: 'addColorStop', args: stop }),
                  }
                },
          set: (t, k: string, v) => {
            t[k] = v
            calls.push({ canvas: id, op: `set:${k}`, args: [v] })
            return true
          },
        })
      }
      return this.__ctx as never
    } as never)
  }
  afterEach(() => {
    vi.restoreAllMocks()
    vi.unstubAllGlobals()
  })
  const img = { width: 800, height: 600 } as HTMLImageElement
  const ops = (op: string) => calls.filter((c) => c.op === op)

  it('parallel: the flat picture goes through one transform', () => {
    install()
    const pic = picture({ cameraPreset: 'isometricTopUp' })
    const out = projectedPictureCanvas(pic, img, 'k-parallel', {})!
    expect(out).toMatchObject(pic.projection!.bounds)
    const m = pic.projection!.matrix
    const t = ops('transform')
    expect(t).toHaveLength(1)
    ;[m[0], m[3], m[1], m[4], m[2], m[5]].forEach((v, i) =>
      expect(t[0]!.args[i] as number).toBeCloseTo(v!, 9),
    )
    // once onto the flat canvas, once through the camera
    expect(ops('drawImage')).toHaveLength(2)
    expect(ops('clip')).toHaveLength(1)
  })

  it('perspective: the flat picture is laid in clipped triangles', () => {
    install()
    const pic = picture({ cameraPreset: 'perspectiveContrastingRightFacing' })
    projectedPictureCanvas(pic, img, 'k-persp', {})
    const pieces = 24 * 24 * 2
    expect(ops('transform')).toHaveLength(pieces)
    expect(ops('drawImage')).toHaveLength(1 + pieces)
    expect(ops('clip')).toHaveLength(1 + pieces)
  })

  it('the line is drawn on the flat picture, so it turns with it', () => {
    install()
    const stroke = { color: '#FFFFFF', widthPx: 12, widthPt: 9 }
    const pic = picture({ cameraPreset: 'isometricTopUp' }, { stroke })
    projectedPictureCanvas(pic, img, 'k-line', {})
    const flat = ops('stroke')
    expect(flat).toHaveLength(1)
    expect(ops('set:lineWidth')[0]!.args[0]).toBe(12)
    // the flat canvas keeps the outer half of the line: 7 px on each side
    const [, , , w, h] = ops('drawImage').at(-1)!.args as number[]
    expect([w, h]).toEqual([W + 14, H + 14])
  })

  it('a straight-on bevel: the picture is laid once and the light is painted on its own layer, the face all over and the strips on top', () => {
    install()
    const pic = picture({ cameraPreset: 'orthographicFront', bevelTop: BEVEL })
    projectedPictureCanvas(pic, img, 'k-bevel', {})
    const relief = pic.projection!.relief!
    expect(relief.cap).toBeUndefined()
    expect(ops('transform')).toHaveLength(0)
    const layer = ops('fillRect').at(-1)!.canvas
    const onLayer = calls.filter((c) => c.canvas === layer)
    const order = onLayer.map((c) => c.op).filter((op) => op === 'fillRect' || op === 'fill')
    expect(order).toEqual(['fillRect', ...relief.faces.map(() => 'fill')])
    // a round bevel: the light runs across every strip, from its own to the next one's
    expect(onLayer.filter((c) => c.op === 'createLinearGradient')).toHaveLength(relief.faces.length)
    const first = relief.faces[0]!
    expect(onLayer.find((c) => c.op === 'createLinearGradient')!.args).toEqual(first.inner!.axis)
    // nothing is summed or washed over the flat picture any more
    for (const mode of ['lighter', 'source-atop', 'destination-out'])
      expect(calls.some((c) => c.op === 'set:globalCompositeOperation' && c.args[0] === mode)).toBe(
        false,
      )
    // the lit picture is read where it was drawn, and that canvas goes onto the one handed out
    const read = ops('getImageData').map((c) => c.canvas)
    const last = ops('drawImage').at(-1)!
    expect(read).toContain((last.args[0] as { __id: number }).__id)
    expect(read).toContain(layer)
  })

  it('a tilted bevel: every strip carries its own piece of the picture and the raised face is laid last', () => {
    install()
    const pic = picture({ cameraPreset: 'isometricTopUp', bevelTop: BEVEL })
    projectedPictureCanvas(pic, img, 'k-bevel-tilted', {})
    const relief = pic.projection!.relief!
    expect(relief.cap).toBeDefined()
    // one transform per triangle, one for the face
    expect(ops('transform')).toHaveLength(relief.faces.length + 1)
    expect(ops('clip')).toHaveLength(1 + relief.faces.length + 1)
    const face = ops('clip').at(-1)!
    expect(face.args[1]).toBe('evenodd')
    expect((face.args[0] as { d: string }).d).toBe(relief.cap!.path)
    // the face hides the strips behind it: its light is painted over theirs, last
    const layer = ops('fillRect').at(-1)!.canvas
    const fills = calls.filter((c) => c.canvas === layer && c.op === 'fill')
    expect(fills).toHaveLength(relief.faces.length + 1)
    expect((fills.at(-1)!.args[0] as { d: string }).d).toBe(relief.cap!.path)
    expect(fills.at(-1)!.args[1]).toBe('evenodd')
  })

  it('a rim that stands higher than the face is laid after it, and lit after it', () => {
    install()
    const pic = picture({
      cameraPreset: 'isometricTopUp',
      bevelTop: { wEmu: 76200, hEmu: 76200, preset: 'relaxedInset' },
    })
    projectedPictureCanvas(pic, img, 'k-bevel-rim', {})
    const relief = pic.projection!.relief!
    const over = relief.faces.filter((f) => f.over).length
    expect(over).toBeGreaterThan(0)
    expect(over).toBeLessThan(relief.faces.length)
    const clips = ops('clip')
    const face = clips.findIndex((c) => (c.args[0] as { d?: string })?.d === relief.cap!.path)
    expect(clips.length - 1 - face).toBe(over)
    const layer = ops('fillRect').at(-1)!.canvas
    const fills = calls.filter((c) => c.canvas === layer && c.op === 'fill')
    const lit = fills.findIndex((c) => (c.args[0] as { d?: string })?.d === relief.cap!.path)
    expect(fills.length - 1 - lit).toBe(over)
  })

  it('an extruded picture with no bevel: the walls are laid out of the picture, then the face', () => {
    install()
    const pic = picture({ cameraPreset: 'isometricLeftDown', extrusionEmu: 457200 })
    projectedPictureCanvas(pic, img, 'k-walls-own', {})
    const relief = pic.projection!.relief!
    expect(relief.faces.length).toBeGreaterThan(0)
    expect(ops('transform')).toHaveLength(relief.faces.length + 1)
    expect(ops('getImageData').length).toBeGreaterThan(0)
  })

  it("the light is worked into the picture's own pixels: multiplied, the highlight added, alpha kept", () => {
    calls.length = 0
    vi.stubGlobal(
      'Path2D',
      class {
        constructor(public d?: string) {}
      },
    )
    const made: Array<{ id: number; put?: Uint8ClampedArray }> = []
    // in the order the layers are made: flat, result, picture, gains, highlights
    const pixels: Record<number, number[]> = {
      3: [100, 200, 40, 128, 100, 200, 40, 255, 10, 10, 10, 255, 7, 7, 7, 0],
      4: [192, 64, 128, 255, 128, 128, 128, 255, 192, 192, 192, 255, 192, 192, 192, 255],
      5: [20, 0, 0, 255, 0, 0, 0, 255, 0, 0, 0, 255, 20, 0, 0, 255],
    }
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(function (
      this: HTMLCanvasElement & { __ctx?: unknown },
    ) {
      if (!this.__ctx) {
        const me: { id: number; put?: Uint8ClampedArray } = { id: made.length + 1 }
        made.push(me)
        this.__ctx = new Proxy(
          {
            getImageData: () => ({ data: new Uint8ClampedArray(pixels[me.id] ?? []) }),
            putImageData: (d: { data: Uint8ClampedArray }) => void (me.put = d.data),
          } as Record<string, unknown>,
          {
            get: (t, k: string) => (k in t ? t[k] : () => ({ addColorStop: () => undefined })),
            set: (t, k: string, v) => {
              t[k] = v
              return true
            },
          },
        )
      }
      return this.__ctx as never
    } as never)
    const pic = picture({
      cameraPreset: 'orthographicFront',
      lightRig: 'threePt',
      lightDir: 't',
      bevelTop: BEVEL,
    })
    expect(pic.projection!.relief!.face.add).toBeGreaterThan(0)
    projectedPictureCanvas(pic, img, 'k-bevel-pixels', {})
    // 192 is a gain of 1.5, 64 of 0.5, 128 of 1; the highlight adds 20; a pixel the picture
    // does not cover stays empty
    expect([...made[2]!.put!]).toEqual([
      170, 120, 60, 128, 100, 200, 40, 255, 15, 15, 15, 255, 7, 7, 7, 0,
    ])
  })

  it('walls of a colour of their own are filled before the picture is drawn', () => {
    install()
    const pic = picture({
      cameraPreset: 'isometricLeftDown',
      extrusionEmu: 457200,
      extrusionColor: '#336699',
    })
    expect(pic.projection!.relief).toBeUndefined()
    projectedPictureCanvas(pic, img, 'k-walls', {})
    const out = ops('transform')[0]!.canvas
    const onOut = calls.filter((c) => c.canvas === out)
    const lastFill = onOut.map((c) => c.op).lastIndexOf('fill')
    expect(onOut.filter((c) => c.op === 'fill')).toHaveLength(pic.projection!.behind.length)
    expect(lastFill).toBeLessThan(onOut.findIndex((c) => c.op === 'drawImage'))
  })

  it('a picture the camera leaves alone, or a place without a canvas, is drawn flat', () => {
    expect(
      projectedPictureCanvas(picture({ cameraPreset: 'orthographicFront' }), img, 'k', {}),
    ).toBeNull()
    expect(
      projectedPictureCanvas(picture({ cameraPreset: 'isometricTopUp' }), img, 'k-none', {}),
    ).toBeNull()
  })
})
