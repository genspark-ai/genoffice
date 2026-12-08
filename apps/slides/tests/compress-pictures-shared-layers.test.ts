/** Compress Pictures: a part several pictures show, and a picture with image effects. */
import { describe, expect, it } from 'vitest'
import {
  createBlankPptx,
  openPptx,
  savePptx,
  type OpenedPptx,
  type PictureElement,
  type SlideElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '@genoffice/pptx-ops'
import { compressOps, type CompressCodec, type CompressPlan } from '../src/main/picture-compress'

const PNG_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
const BAKED_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
const png = `data:image/png;base64,${PNG_B64}`

/** every image counts as 400 x 300; what comes out says which image it was made from and how */
const calls: Array<{ from: number; plan: CompressPlan }> = []
const codec: CompressCodec = {
  size: () => ({ width: 400, height: 300 }),
  render: (bytes, plan) => {
    const from = bytes.reduce((a, b) => (a + b) % 251, 0)
    calls.push({ from, plan })
    return Uint8Array.from([from, plan.size.width % 256, plan.size.height % 256, plan.crop ? 1 : 0])
  },
}

const pictures = (opened: OpenedPptx): PictureElement[] =>
  opened.deck.slides[0]!.elements.filter((e): e is PictureElement => e.type === 'picture')
const media = (opened: OpenedPptx): string[] =>
  [...opened.archive.entries.keys()].filter((p) => p.startsWith('ppt/media/')).sort()

async function deck(frames: Array<{ cx: number; cy: number }>): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  const r = runTxn(opened, {
    ops: frames.map((f, i) => ({
      op: 'addPicture',
      target: { slide: 0 },
      bytes: png,
      offset: { x: i * 100000, y: 0, ...f },
    })),
  })
  expect(r.applied).toBe(true)
  return openPptx(await savePptx(opened))
}

const run = (opened: OpenedPptx, deleteCropped = true, sourceIds?: string[]) => {
  calls.length = 0
  return compressOps(
    opened.deck.slides,
    (p) => opened.archive.readBytes(p),
    { slideIndex: 0, ppi: 96, deleteCropped, ...(sourceIds ? { sourceIds } : {}) },
    codec,
  )
}

describe('Compress Pictures on a part several pictures show', () => {
  it('resamples it once, for the largest picture, and the pictures still share one part', async () => {
    // 1 in and 2 in wide at 96 ppi: 96 and 192 px of the 400
    let opened = await deck([
      { cx: 914400, cy: 685800 },
      { cx: 1828800, cy: 1371600 },
    ])
    expect(media(opened)).toHaveLength(1)
    const { ops } = run(opened)
    expect(calls).toHaveLength(1)
    expect(calls[0]!.plan.size).toEqual({ width: 192, height: 144 })
    expect(ops).toHaveLength(2)
    expect(ops[0]!.bytes).toBe(ops[1]!.bytes)
    expect(runTxn(opened, { ops }).applied).toBe(true)
    opened = await openPptx(await savePptx(opened))
    const [a, b] = pictures(opened)
    expect(a!.mediaRef).toBe(b!.mediaRef)
    expect(media(opened)).toEqual([a!.mediaRef])
    expect([...opened.archive.readBytes(a!.mediaRef)!]).toEqual([...ops[0]!.bytes])
  })

  it('keeps the cropped areas when the pictures crop it differently', async () => {
    const opened = await deck([
      { cx: 914400, cy: 685800 },
      { cx: 914400, cy: 685800 },
    ])
    const [a] = pictures(opened)
    const crop = { l: 0.25, t: 0, r: 0.25, b: 0 }
    expect(
      runTxn(opened, {
        ops: [{ op: 'setPictureSrcRect', target: { slide: 0, el: a!.id }, srcRect: crop }],
      }).applied,
    ).toBe(true)
    const { ops } = run(opened)
    expect(calls).toHaveLength(1)
    expect(calls[0]!.plan.crop).toBeUndefined()
    expect(ops.map((o) => o.keepSrcRect)).toEqual([true, true])
    expect(runTxn(opened, { ops }).applied).toBe(true)
    expect(pictures(opened).map((p) => p.srcRect)).toEqual([crop, undefined])
  })

  it('leaves the part to a picture that was not selected', async () => {
    let opened = await deck([
      { cx: 914400, cy: 685800 },
      { cx: 914400, cy: 685800 },
    ])
    const [a, b] = pictures(opened)
    const { ops } = run(opened, true, [a!.id])
    expect(ops).toHaveLength(1)
    expect(runTxn(opened, { ops }).applied).toBe(true)
    opened = await openPptx(await savePptx(opened))
    expect(media(opened)).toHaveLength(2)
    expect(pictures(opened)[1]!.mediaRef).toBe(b!.mediaRef)
  })
})

describe('Compress Pictures on a picture with image effects', () => {
  async function effected(): Promise<OpenedPptx> {
    const opened = await deck([{ cx: 914400, cy: 685800 }])
    const r = runTxn(opened, {
      ops: [
        {
          op: 'formatPicture',
          target: { slide: 0, el: pictures(opened)[0]!.id },
          patch: { imageEffects: { saturation: 2 }, baked: { base64: BAKED_B64, ext: 'png' } },
        },
      ],
    })
    expect(r.applied).toBe(true)
    return openPptx(await savePptx(opened))
  }

  it('resamples the picture and the one its effects are worked out from, and keeps the effects', async () => {
    let opened = await effected()
    const before = pictures(opened)[0]!
    expect(before.layerRef).toBeTruthy()
    expect(before.layerRef).not.toBe(before.mediaRef)
    const { ops } = run(opened)
    expect(ops).toHaveLength(1)
    expect(calls).toHaveLength(2)
    expect(calls[1]!.plan).toEqual(calls[0]!.plan)
    expect(ops[0]!.layerBytes).toBeDefined()
    expect(runTxn(opened, { ops }).applied).toBe(true)
    opened = await openPptx(await savePptx(opened))
    const after = pictures(opened)[0]!
    expect(after.imgEffects).toEqual({ saturation: 2 })
    expect([...opened.archive.readBytes(after.mediaRef)!]).toEqual([...ops[0]!.bytes])
    expect([...opened.archive.readBytes(after.layerRef!)!]).toEqual([...ops[0]!.layerBytes!])
    // the two parts before the compression are gone with it
    expect(media(opened).sort()).toEqual([after.mediaRef, after.layerRef!].sort())
  })

  it('cuts the same area from both, so the effects can still be changed on the cropped picture', async () => {
    const opened = await effected()
    const crop = { l: 0.25, t: 0, r: 0.25, b: 0 }
    expect(
      runTxn(opened, {
        ops: [
          {
            op: 'setPictureSrcRect',
            target: { slide: 0, el: pictures(opened)[0]!.id },
            srcRect: crop,
          },
        ],
      }).applied,
    ).toBe(true)
    const { ops } = run(opened)
    expect(calls.map((c) => c.plan.crop)).toEqual([
      { x: 100, y: 0, width: 200, height: 300 },
      { x: 100, y: 0, width: 200, height: 300 },
    ])
    expect(runTxn(opened, { ops }).applied).toBe(true)
    const after = pictures(opened)[0]!
    expect(after.srcRect).toBeUndefined()
    expect(after.imgEffects).toEqual({ saturation: 2 })
  })

  it('cuts nothing above a layer it cannot read, and leaves that layer alone', () => {
    const el = {
      id: 'p',
      type: 'picture',
      mediaRef: 'ppt/media/image1.png',
      layerRef: 'ppt/media/hdphoto1.wdp',
      srcRect: { l: 0.25, t: 0, r: 0.25, b: 0 },
      transform: { offset: { x: 0, y: 0, cx: 914400, cy: 1371600 } },
    } as unknown as SlideElement
    calls.length = 0
    const { ops } = compressOps(
      [{ elements: [el] }],
      () => new Uint8Array(500),
      { slideIndex: 0, ppi: 96, deleteCropped: true },
      codec,
    )
    expect(calls).toHaveLength(1)
    expect(calls[0]!.plan.crop).toBeUndefined()
    expect(ops).toHaveLength(1)
    expect(ops[0]).toMatchObject({ keepSrcRect: true, keepEffects: true })
    expect(ops[0]!.layerBytes).toBeUndefined()
  })

  it('never touches a vector picture', () => {
    const vector = (mediaRef: string) =>
      ({
        id: mediaRef,
        type: 'picture',
        mediaRef,
        transform: { offset: { x: 0, y: 0, cx: 914400, cy: 914400 } },
      }) as unknown as SlideElement
    const { ops } = compressOps(
      [{ elements: ['a.emf', 'b.wmf', 'c.svg'].map((n) => vector(`ppt/media/${n}`)) }],
      () => new Uint8Array(500),
      { slideIndex: 0, ppi: 96, deleteCropped: true },
      codec,
    )
    expect(ops).toEqual([])
  })
})
