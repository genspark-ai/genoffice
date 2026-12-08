/** After a crop command on one picture the handles go back up on the picture as it is now, not as it was. */
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { PictureRenderNode, RenderSlide } from '@genoffice/pptx-render'
import type { ActionCtx } from '../src/renderer/action-context'
import { runCropCommand } from '../src/renderer/picture-format-actions'

const startCrop = vi.fn()
vi.mock('../src/renderer/picture-edit-actions', () => ({
  startCrop: (ctx: unknown) => startCrop(ctx),
}))

const picture = (srcRect?: PictureRenderNode['srcRect']): PictureRenderNode =>
  ({
    id: 'r_a',
    type: 'picture',
    sourceId: 'a',
    box: { x: 0, y: 0, w: 200, h: 100, rotationDeg: 0, flipH: false, flipV: false },
    ...(srcRect ? { srcRect } : {}),
  }) as PictureRenderNode

describe('crop handles after Aspect Ratio', () => {
  afterEach(() => vi.unstubAllGlobals())

  it('wait for the slide that came back to be the one shown', async () => {
    const before = { nodes: [picture()] } as unknown as RenderSlide
    const after = { nodes: [picture({ l: 0.25, t: 0, r: 0.25, b: 0 })] } as unknown as RenderSlide
    let shown = before
    const frames: Array<() => void> = []
    vi.stubGlobal('requestAnimationFrame', (run: () => void) => frames.push(run))
    vi.stubGlobal('window', {
      slidesApi: { editPictureSrcRects: vi.fn(async () => after) },
    })
    const ctx = () =>
      ({
        slide: shown,
        current: 0,
        selectedIds: ['a'],
        enteredGroupId: null,
        cropTarget: null,
        images: new Map(),
        applySlide: vi.fn(),
        setDirty: vi.fn(),
        setStatus: vi.fn(),
        setCropTarget: vi.fn(),
      }) as unknown as ActionCtx
    await runCropCommand(ctx, { kind: 'aspect', w: 1, h: 1 })
    // two frames pass before the new slide is rendered
    frames.shift()!()
    frames.shift()!()
    expect(startCrop).not.toHaveBeenCalled()
    shown = after
    frames.shift()!()
    expect(startCrop).toHaveBeenCalledTimes(1)
    expect((startCrop.mock.calls[0]![0] as ActionCtx).slide).toBe(after)
    expect(frames).toHaveLength(0)
  })

  it('go up after Fit too, whose frame is wider than the image', async () => {
    startCrop.mockClear()
    const pic = { ...picture(), dataUrl: 'data:x' } as PictureRenderNode
    const before = { nodes: [pic] } as unknown as RenderSlide
    const after = {
      nodes: [{ ...pic, srcRect: { l: -0.25, t: 0, r: -0.25, b: 0 } }],
    } as unknown as RenderSlide
    let shown = before
    const frames: Array<() => void> = []
    vi.stubGlobal('requestAnimationFrame', (run: () => void) => frames.push(run))
    const editPictureSrcRects = vi.fn(async () => after)
    vi.stubGlobal('window', { slidesApi: { editPictureSrcRects } })
    const ctx = () =>
      ({
        slide: shown,
        current: 0,
        selectedIds: ['a'],
        enteredGroupId: null,
        cropTarget: null,
        // a square image in the 2:1 frame
        images: new Map([['data:x', { naturalWidth: 100, naturalHeight: 100 }]]),
        applySlide: vi.fn(),
        setDirty: vi.fn(),
        setStatus: vi.fn(),
        setCropTarget: vi.fn(),
      }) as unknown as ActionCtx
    await runCropCommand(ctx, { kind: 'fit' })
    expect(editPictureSrcRects).toHaveBeenCalledTimes(1)
    shown = after
    frames.shift()!()
    expect(startCrop).toHaveBeenCalledTimes(1)
  })

  it('are not put up when the reader has gone to another slide meanwhile', async () => {
    startCrop.mockClear()
    const before = { nodes: [picture()] } as unknown as RenderSlide
    const after = { nodes: [picture({ l: 0.25, t: 0, r: 0.25, b: 0 })] } as unknown as RenderSlide
    let current = 0
    const frames: Array<() => void> = []
    vi.stubGlobal('requestAnimationFrame', (run: () => void) => frames.push(run))
    vi.stubGlobal('window', {
      slidesApi: { editPictureSrcRects: vi.fn(async () => after) },
    })
    const ctx = () =>
      ({
        slide: before,
        current,
        selectedIds: ['a'],
        enteredGroupId: null,
        cropTarget: null,
        images: new Map(),
        applySlide: vi.fn(),
        setDirty: vi.fn(),
        setStatus: vi.fn(),
        setCropTarget: vi.fn(),
      }) as unknown as ActionCtx
    await runCropCommand(ctx, { kind: 'aspect', w: 1, h: 1 })
    current = 1
    frames.shift()!()
    expect(startCrop).not.toHaveBeenCalled()
    expect(frames).toHaveLength(0)
  })
})
