/** Compress Pictures: tiled fills, page backgrounds, the handout master, JPEG quality and a PNG rewritten as a JPEG. */
import { crc32 } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import {
  addElement,
  createBlankPptx,
  ensurePageMaster,
  openPptx,
  parseMasterPart,
  savePptx,
  type Fill,
  type OpenedPptx,
  type PictureElement,
  type Slide,
  type SlideElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '@genoffice/pptx-ops'
import { imageDpiFromBytes, resolveFill } from '@genoffice/pptx-render'
import {
  compressOps,
  compressTargets,
  jpegQuality,
  withDpi,
  type CompressCodec,
  type CompressPlan,
} from '../src/main/picture-compress'

const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  'base64',
)
const INCH = 914400
/** image k is a part of its own; its pixel size is SIZE[k] */
const image = (k: number): Uint8Array => Uint8Array.from([...PNG, ...new Array<number>(k).fill(k)])
const SIZE: Record<number, { width: number; height: number }> = {
  1: { width: 1200, height: 800 },
  2: { width: 2400, height: 1600 },
  3: { width: 1500, height: 1000 },
}
const made = (bytes: Uint8Array): boolean => bytes.length === 4

type Call = { from: number; plan: CompressPlan; quality: number | null }
const calls: Call[] = []
const codec = (more: Partial<CompressCodec> = {}): CompressCodec => ({
  size: (bytes) => SIZE[bytes.length - PNG.length] ?? null,
  render: (bytes, plan, quality) => {
    const from = bytes.length - PNG.length
    calls.push({ from, plan, quality })
    return Uint8Array.from([from, plan.size.width % 256, plan.size.height % 256, quality ?? 0])
  },
  ...more,
})

type Part = { part: string; slide: Slide; elements: SlideElement[] }
function run(
  opened: OpenedPptx,
  choice: { ppi: number | null; sourceIds?: string[]; original?: boolean },
  using: CompressCodec = codec(),
  parts: Part[] = [],
) {
  calls.length = 0
  const out = compressOps(
    [...opened.deck.slides, ...parts],
    (p) => opened.archive.readBytes(p),
    { slideIndex: 0, deleteCropped: true, pageSize: opened.deck.size, ...choice },
    using,
  )
  const seeded = new Map(parts.map((p) => [p.part, p.slide] as const))
  return { ...out, apply: () => runTxn(opened, { ops: out.ops, parts: seeded }) }
}

const reopened = async (opened: OpenedPptx): Promise<OpenedPptx> => openPptx(await savePptx(opened))

/** a 4 x 3 in rectangle tiled with image 1 (1200 x 800) at 25% */
async function tiled(): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  const slide = opened.deck.slides[0]!
  const offset = { x: 0, y: 0, cx: 4 * INCH, cy: 3 * INCH }
  const id = addElement(slide, { kind: 'rect', offset }).id
  const r = runTxn(opened, {
    ops: [
      {
        op: 'setImageFill',
        target: { slide: 0, el: id },
        source: { bytes: image(1), ext: 'png' },
        tile: true,
      },
    ],
  })
  expect(r.applied).toBe(true)
  // the fill is written at 100%: the file is saved, its scale set to 25%, and read again
  const saved = await reopened(opened)
  const path = saved.deck.slides[0]!.path
  const xml = saved.archive.readText(path)!
  expect(xml).toContain('sx="100000" sy="100000"')
  ;(saved.archive.entries as Map<string, Uint8Array>).set(
    path,
    Buffer.from(xml.replace('sx="100000" sy="100000"', 'sx="25000" sy="25000"'), 'utf8'),
  )
  return reopened(saved)
}

describe('Compress Pictures on a tiled picture fill', () => {
  it('resamples it to pixels x scale x ppi / 144, whatever the size of the shape', async () => {
    const opened = await tiled()
    expect(compressTargets(opened.deck.slides[0]!.elements)[0]!.tile).toEqual({
      sx: 0.25,
      sy: 0.25,
    })
    const size = (ppi: number) => {
      run(opened, { ppi })
      return calls[0]!.plan.size
    }
    // PowerPoint: 200 x 133, 313 x 208, 458 x 306, 688 x 458
    expect(size(96)).toEqual({ width: 200, height: 133 })
    expect(size(150)).toEqual({ width: 313, height: 208 })
    expect(size(220)).toEqual({ width: 458, height: 306 })
    expect(size(330)).toEqual({ width: 688, height: 458 })
  })

  it('a tile of an image that declares a resolution is measured by it', async () => {
    const opened = await tiled()
    run(opened, { ppi: 96 }, codec({ dpi: (b) => (made(b) ? undefined : { x: 72, y: 72 }) }))
    expect(calls[0]!.plan.size).toEqual({ width: 400, height: 267 })
  })

  it('the scale stays as written and the new part declares the resolution chosen, so the tile is drawn smaller', async () => {
    let opened = await tiled()
    // what a JPEG encoder writes: a JFIF header that declares no resolution
    const jpeg = [
      0xff, 0xd8, 0xff, 0xe0, 0, 16, 0x4a, 0x46, 0x49, 0x46, 0, 1, 1, 0, 0, 1, 0, 1, 0, 0,
    ]
    const using = codec({ render: () => Uint8Array.from([...jpeg, 0xff, 0xd9]) })
    const { ops, apply } = run(opened, { ppi: 96 }, using)
    expect(ops).toHaveLength(1)
    expect(ops[0]).toMatchObject({ fill: true })
    expect(ops[0]).not.toHaveProperty('tileScale')
    expect(imageDpiFromBytes(ops[0]!.bytes)).toEqual({ x: 96, y: 96 })
    expect(apply().failures).toBeUndefined()
    opened = await reopened(opened)
    const box = opened.deck.slides[0]!.elements[0]! as SlideElement & { fill: Fill }
    expect(box.anchor.originalXml).toMatch(/<a:tile tx="0" ty="0" sx="25000" sy="25000"/)
    // 1200 px at 144 dpi x 25% was 200 px of a 96 dpi page; 200 px at 96 dpi x 25% is 50
    const drawn = (px: number, bytes: Uint8Array) => {
      const url = `data:image/jpeg;base64,${Buffer.from(bytes).toString('base64')}`
      const fill = resolveFill(box.fill, { widthPx: 1280, heightPx: 720, scale: 1 }, () => url)
      return fill.kind === 'image' ? px * fill.tile!.scaleX : NaN
    }
    expect(drawn(1200, Uint8Array.from(jpeg))).toBeCloseTo(200)
    expect(drawn(200, ops[0]!.bytes)).toBeCloseTo(50)
  })
})

describe('withDpi', () => {
  const read = (b: Uint8Array) => imageDpiFromBytes(b)

  it('sets the density of a JFIF header, and adds the header to a JPEG without one', () => {
    const jfif = Uint8Array.from([
      ...[0xff, 0xd8, 0xff, 0xe0, 0, 16, 0x4a, 0x46, 0x49, 0x46, 0, 1, 1, 0, 0, 1, 0, 1, 0, 0],
      ...[0xff, 0xd9],
    ])
    const a = withDpi(jfif, 330)
    expect(a).toHaveLength(jfif.length)
    expect(read(a)).toEqual({ x: 330, y: 330 })
    expect(read(jfif)).toBeUndefined()
    const bare = Uint8Array.from([
      0xff,
      0xd8,
      0xff,
      0xdb,
      0,
      2,
      ...new Array<number>(12).fill(0),
      0xff,
      0xd9,
    ])
    const b = withDpi(bare, 150)
    expect(read(b)).toEqual({ x: 150, y: 150 })
    expect([...b.subarray(20)]).toEqual([...bare.subarray(2)])
  })

  it('gives a PNG one pHYs chunk after its header, in place of the one it had', () => {
    const once = withDpi(new Uint8Array(PNG), 96)
    expect(read(once)!.x).toBeCloseTo(96, 1)
    expect(String.fromCharCode(...once.subarray(37, 41))).toBe('pHYs')
    const twice = withDpi(once, 220)
    expect(twice).toHaveLength(once.length)
    expect(read(twice)!.y).toBeCloseTo(220, 1)
    expect([...twice.subarray(54)]).toEqual([...PNG.subarray(33)])
    // the chunk's checksum, as a reader verifies it
    expect(new DataView(twice.buffer).getUint32(50)).toBe(crc32(twice.subarray(37, 50)))
  })

  it('leaves other bytes alone', () => {
    const other = Uint8Array.from([1, 2, 3, 4])
    expect(withDpi(other, 96)).toBe(other)
  })
})

/** the slide's own background is image 2 (2400 x 1600), stretched over a 13.33 x 7.5 in page */
async function withBackground(): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  const r = runTxn(opened, {
    ops: [
      {
        op: 'setBackground',
        target: { slide: 0 },
        kind: 'image',
        source: { bytes: image(2), ext: 'png' },
      },
    ],
  })
  expect(r.applied).toBe(true)
  return reopened(opened)
}

describe('Compress Pictures, All pictures, on a slide background', () => {
  it('scales it to the page at Email and On-screen, and leaves it where the page needs more', async () => {
    const opened = await withBackground()
    const size = (ppi: number) => {
      run(opened, { ppi })
      return calls[0]?.plan.size
    }
    // 1600 rows on 7.5 in are 213 ppi as a whole number: 1600 x 96 / 213 and 1600 x 150 / 213
    expect(size(96)).toEqual({ width: 1280, height: 721 })
    expect(size(150)).toEqual({ width: 2000, height: 1127 })
    expect(size(220)).toBeUndefined()
    expect(size(330)).toBeUndefined()
  })

  it('swaps the part the background points at, and the slide still has its background', async () => {
    let opened = await withBackground()
    const before = (opened.deck.slides[0]!.background as { mediaRef: string }).mediaRef
    const { ops, apply } = run(opened, { ppi: 96 })
    expect(ops).toEqual([expect.objectContaining({ target: { slide: 0 }, background: true })])
    expect(apply().failures).toBeUndefined()
    opened = await reopened(opened)
    const bg = opened.deck.slides[0]!.background as { type: string; mediaRef: string }
    expect(bg.type).toBe('image')
    expect([...opened.archive.readBytes(bg.mediaRef)!]).toEqual([2, 1280 % 256, 721 % 256, 0])
    expect(bg.mediaRef === before || !opened.archive.entries.has(before)).toBe(true)
    expect(opened.deck.slides[0]!.bodyPrefix).toMatch(
      /<p:bg><p:bgPr><a:blipFill><a:blip r:embed="[^"]+"\/><a:stretch>/,
    )
  })

  it('a picture of the same image keeps the rows it needs: the part takes the larger of each side', async () => {
    const opened = await withBackground()
    const mediaPath = (opened.deck.slides[0]!.background as { mediaRef: string }).mediaRef
    // 12.5 x 8.33 in needs 1200 x 800 at Email: narrower than the page's 1280 x 720, and taller
    const offset = { x: 0, y: 0, cx: 12.5 * INCH, cy: (25 / 3) * INCH }
    const added = runTxn(opened, {
      ops: [{ op: 'addPicture', target: { slide: 0 }, bytes: image(2), ext: 'png', offset }],
    })
    expect(added.applied).toBe(true)
    const pic = opened.deck.slides[0]!.elements[0] as PictureElement
    expect(pic.mediaRef).toBe(mediaPath)
    const { ops } = run(opened, { ppi: 96 })
    expect(ops).toHaveLength(2)
    expect(calls.map((c) => c.plan.size)).toEqual([{ width: 1280, height: 800 }])
  })

  it('Selected pictures only never takes the background', async () => {
    const opened = await withBackground()
    expect(run(opened, { ppi: 96, sourceIds: [] }).ops).toHaveLength(0)
  })

  it('names a page that has no background picture of its own', async () => {
    const opened = await openPptx(await createBlankPptx())
    const r = runTxn(opened, {
      ops: [
        {
          op: 'replacePicture',
          target: { slide: 0 },
          background: true,
          bytes: image(1),
          ext: 'png',
        },
      ],
    })
    expect(r.failures?.[0]?.error).toContain('no background picture of its own')
  })
})

describe('Compress Pictures, All pictures, on the handout master', () => {
  it('resamples a picture on it through its part', async () => {
    let opened = await openPptx(await createBlankPptx())
    const part = ensurePageMaster(opened.archive, 'handout')!
    const entries = opened.archive.entries as Map<string, Uint8Array>
    const put = (path: string, edit: (xml: string) => string): void => {
      entries.set(path, Buffer.from(edit(opened.archive.readText(path)!), 'utf8'))
    }
    entries.set('ppt/media/image90.png', image(2))
    put(part, (xml) =>
      xml.replace(
        '</p:spTree>',
        '<p:pic><p:nvPicPr><p:cNvPr id="93" name="Handout picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
          '<p:blipFill><a:blip r:embed="rIdPic"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
          `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${2.4 * INCH}" cy="${1.6 * INCH}"/></a:xfrm>` +
          '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:spTree>',
      ),
    )
    put(part.replace(/([^/]+)$/, '_rels/$1.rels'), (xml) =>
      xml.replace(
        '</Relationships>',
        '<Relationship Id="rIdPic" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image90.png"/></Relationships>',
      ),
    )
    opened = await reopened(opened)
    const slide = parseMasterPart(opened.archive, part)!
    const { ops, apply } = run(opened, { ppi: 96 }, codec(), [
      { part, slide, elements: slide.elements },
    ])
    // PowerPoint: 230 x 154
    expect(calls.map((c) => c.plan.size)).toEqual([{ width: 230, height: 154 }])
    expect(ops.map((o) => o.target)).toEqual([{ part, el: expect.any(String) }])
    expect(apply().failures).toBeUndefined()
    opened = await reopened(opened)
    const pic = parseMasterPart(opened.archive, part)!.elements.find(
      (e): e is PictureElement => e.type === 'picture',
    )!
    expect([...opened.archive.readBytes(pic.mediaRef)!]).toEqual([2, 230, 154, 0])
  })
})

/** one 3 x 2 in picture of image 3 (1500 x 1000), stored under `ext` */
async function onePicture(ext: 'png' | 'jpg'): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  const r = runTxn(opened, {
    ops: [
      {
        op: 'addPicture',
        target: { slide: 0 },
        bytes: image(3),
        ext,
        offset: { x: 0, y: 0, cx: 3 * INCH, cy: 2 * INCH },
      },
    ],
  })
  expect(r.applied).toBe(true)
  return reopened(opened)
}

describe('Compress Pictures, the quality a JPEG is stored at', () => {
  it('is what PowerPoint writes at each resolution', async () => {
    expect([96, 150, 220, 330].map((ppi) => jpegQuality(ppi))).toEqual([93, 93, 96, 96])
    expect(jpegQuality(null, true)).toBe(100)
    const opened = await onePicture('jpg')
    const quality = (ppi: number) => {
      run(opened, { ppi })
      return calls[0]!.quality
    }
    expect([96, 150, 220, 330].map(quality)).toEqual([93, 93, 96, 96])
  })
})

describe('Compress Pictures on a PNG', () => {
  const opaque = codec({ opaque: () => true })
  const ext = (opened: OpenedPptx, ppi: number, using: CompressCodec) =>
    run(opened, { ppi }, using).ops.map((o) => [
      o.ext,
      calls[0]!.quality,
      calls[0]!.plan.size.width,
    ])

  it('an opaque one is rewritten as a JPEG at Print and On-screen, and stays a PNG at Email and HD', async () => {
    const opened = await onePicture('png')
    // PowerPoint: PNG 288 x 192, JPEG 450 x 300, JPEG 660 x 440, PNG 990 x 660
    expect(ext(opened, 96, opaque)).toEqual([['png', null, 288]])
    expect(ext(opened, 150, opaque)).toEqual([['jpeg', 93, 450]])
    expect(ext(opened, 220, opaque)).toEqual([['jpeg', 96, 660]])
    expect(ext(opened, 330, opaque)).toEqual([['png', null, 990]])
  })

  it('one with see-through pixels, or one whose pixels cannot be read, stays a PNG', async () => {
    const opened = await onePicture('png')
    expect(ext(opened, 150, codec({ opaque: () => false }))).toEqual([['png', null, 450]])
    expect(ext(opened, 220, codec())).toEqual([['png', null, 660]])
  })

  it('one with a colour set transparent stays a PNG: the colour holds only for the exact pixels', async () => {
    const opened = await onePicture('png')
    const pic = opened.deck.slides[0]!.elements[0] as PictureElement
    pic.clrChange = { from: '#FFFFFF', to: '#FFFFFF00' }
    expect(ext(opened, 150, opaque)).toEqual([['png', null, 450]])
  })

  it('the JPEG is a part of its own kind, named in the content types, and the picture shows it', async () => {
    let opened = await onePicture('png')
    const { apply } = run(opened, { ppi: 150 }, opaque)
    expect(apply().failures).toBeUndefined()
    opened = await reopened(opened)
    const pic = opened.deck.slides[0]!.elements[0] as PictureElement
    expect(pic.mediaRef).toMatch(/\.jpeg$/)
    expect([...opened.archive.readBytes(pic.mediaRef)!]).toEqual([3, 450 % 256, 300 % 256, 93])
    expect(opened.archive.readText('[Content_Types].xml')).toMatch(
      /<Default Extension="jpeg" ContentType="image\/jpeg"\/>/,
    )
    const media = [...opened.archive.entries.keys()].filter((p) => p.startsWith('ppt/media/'))
    expect(media).toEqual([pic.mediaRef])
  })
})
