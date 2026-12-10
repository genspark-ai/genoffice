/** Compress Pictures, whole file: pictures that fill shapes, pictures on layouts and masters; High Fidelity. */
import { describe, expect, it } from 'vitest'
import {
  addElement,
  createBlankPptx,
  listMasterParts,
  openPptx,
  ownPictureFill,
  parseMasterPart,
  savePptx,
  type GroupElement,
  type OpenedPptx,
  type PictureElement,
  type Slide,
  type SlideElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '@genoffice/pptx-ops'
import {
  compressOps,
  compressPlan,
  compressTargets,
  type CompressCodec,
  type CompressPlan,
} from '../src/main/picture-compress'

const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  'base64',
)
/** the same picture as a part of its own: a different count of trailing bytes */
const image = (k: number): Uint8Array => Uint8Array.from([...PNG, ...new Array<number>(k).fill(k)])
const INCH = 914400

/** every image counts as 3000 x 2000; what comes out names its source and its plan */
const calls: Array<{ from: number; plan: CompressPlan }> = []
const codec: CompressCodec = {
  size: () => ({ width: 3000, height: 2000 }),
  render: (bytes, plan) => {
    const from = bytes.length - PNG.length
    calls.push({ from, plan })
    return Uint8Array.from([from, plan.size.width % 256, plan.size.height % 256, plan.crop ? 1 : 0])
  },
}

const LAYOUT_PIC = (rid: string): string =>
  '<p:pic><p:nvPicPr><p:cNvPr id="90" name="Layout picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
  `<p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
  `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${2.4 * INCH}" cy="${1.6 * INCH}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'

/**
 * Slide 1: a picture cropped 20% on the left (2.4 x 2 in), an ellipse the second image
 * fills (3 x 2 in), a group holding a rectangle the third image fills. The fourth image
 * is a picture on the first layout (2.4 x 1.6 in).
 */
async function deck(): Promise<{ opened: OpenedPptx; layout: string }> {
  let opened = await openPptx(await createBlankPptx())
  const slide = opened.deck.slides[0]!
  const at = (x: number, cx = 3 * INCH) => ({ x, y: 0, cx, cy: 2 * INCH })
  const oval = addElement(slide, { kind: 'ellipse', offset: at(4 * INCH) }).id
  const inner = addElement(slide, { kind: 'rect', offset: at(8 * INCH) }).id
  const mate = addElement(slide, { kind: 'rect', offset: at(12 * INCH, INCH) }).id
  const r = runTxn(opened, {
    ops: [
      {
        op: 'addPicture',
        target: { slide: 0 },
        bytes: image(1),
        ext: 'png',
        offset: at(0, 2.4 * INCH),
      },
      {
        op: 'setImageFill',
        target: { slide: 0, el: oval },
        source: { bytes: image(2), ext: 'png' },
      },
      {
        op: 'setImageFill',
        target: { slide: 0, el: inner },
        source: { bytes: image(3), ext: 'png' },
      },
      { op: 'groupElements', target: { slide: 0 }, els: [inner, mate] },
    ],
  })
  expect(r.failures).toBeUndefined()
  const pic = opened.deck.slides[0]!.elements.find((e) => e.type === 'picture')!
  expect(
    runTxn(opened, {
      ops: [
        {
          op: 'setPictureSrcRect',
          target: { slide: 0, el: pic.id },
          srcRect: { l: 0.2, t: 0, r: 0, b: 0 },
        },
      ],
    }).failures,
  ).toBeUndefined()
  const layout = listMasterParts(opened.archive).find((p) => p.kind === 'layout')!.partPath
  const entries = opened.archive.entries as Map<string, Uint8Array>
  const put = (path: string, edit: (xml: string) => string): void => {
    entries.set(path, Buffer.from(edit(opened.archive.readText(path)!), 'utf8'))
  }
  entries.set('ppt/media/image90.png', image(4))
  put(layout, (xml) => xml.replace('</p:spTree>', `${LAYOUT_PIC('rIdPic')}</p:spTree>`))
  put(layout.replace(/([^/]+)$/, '_rels/$1.rels'), (xml) =>
    xml.replace(
      '</Relationships>',
      '<Relationship Id="rIdPic" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image90.png"/></Relationships>',
    ),
  )
  opened = await openPptx(await savePptx(opened))
  return { opened, layout }
}

type Part = { part: string; slide: Slide; elements: SlideElement[] }
const partsOf = (opened: OpenedPptx): Part[] =>
  listMasterParts(opened.archive).flatMap((p) => {
    const slide = parseMasterPart(opened.archive, p.partPath)
    return slide ? [{ part: p.partPath, slide, elements: slide.elements }] : []
  })

function run(
  opened: OpenedPptx,
  choice: { ppi: number | null; deleteCropped?: boolean; sourceIds?: string[]; original?: boolean },
) {
  calls.length = 0
  const parts = choice.sourceIds ? [] : partsOf(opened)
  const made = compressOps(
    [...opened.deck.slides, ...parts],
    (p) => opened.archive.readBytes(p),
    { slideIndex: 0, deleteCropped: true, ...choice },
    codec,
  )
  const seeded = new Map(parts.map((p) => [p.part, p.slide] as const))
  return { ...made, apply: () => runTxn(opened, { ops: made.ops, parts: seeded }) }
}

const media = (opened: OpenedPptx): Map<string, string> =>
  new Map(
    [...opened.archive.entries.entries()]
      .filter(([p]) => p.startsWith('ppt/media/'))
      .map(([p, b]) => [p, Buffer.from(b).toString('base64')] as const),
  )
const fillRef = (el: SlideElement | undefined): string | undefined =>
  (el as { fill?: { mediaRef?: string } } | undefined)?.fill?.mediaRef

describe('Compress Pictures, All pictures in this file', () => {
  it('finds a picture that fills a shape, on the slide and inside a group, at the size it is shown', async () => {
    const { opened } = await deck()
    const els = opened.deck.slides[0]!.elements
    const found = compressTargets(els)
    expect(found.map((t) => t.el!.type).sort()).toEqual(['picture', 'shape', 'shape'])
    const fills = found.filter((t) => t.fill)
    expect(fills).toHaveLength(2)
    for (const t of fills) {
      expect(t.frame.cx).toBeCloseTo(3 * INCH, -2)
      expect(t.frame.cy).toBeCloseTo(2 * INCH, -2)
    }
    const grp = els.find((e) => e.type === 'group') as GroupElement
    expect(fills.map((t) => t.groupId)).toContain(grp.id)
    // a shape with another fill has no picture to compress
    const plain = grp.children.find((c) => fillRef(c) === undefined)!
    expect(ownPictureFill({ elements: els }, plain.id, grp.id)).toBeNull()
  })

  it('finds a tiled picture fill, with the scale of its tile', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const id = addElement(slide, { kind: 'rect', offset: { x: 0, y: 0, cx: INCH, cy: INCH } }).id
    const filled = runTxn(opened, {
      ops: [
        {
          op: 'setImageFill',
          target: { slide: 0, el: id },
          source: { bytes: image(1), ext: 'png' },
          tile: true,
        },
      ],
    })
    expect(filled.applied).toBe(true)
    expect(compressTargets(slide.elements).map((t) => t.tile)).toEqual([{ sx: 1, sy: 1 }])
  })

  it('resamples the fills and the layout picture at Email size, and the file reopens with them', async () => {
    const built = await deck()
    const { layout } = built
    let { opened } = built
    const { ops, apply } = run(opened, { ppi: 96 })
    // PowerPoint: 230 x 192, 288 x 192, 288 x 192, and 230 x 154 on the layout
    const size = (from: number) => calls.find((c) => c.from === from)!.plan.size
    expect(size(1)).toEqual({ width: 230, height: 192 })
    expect(size(2)).toEqual({ width: 288, height: 192 })
    expect(size(3)).toEqual({ width: 288, height: 192 })
    expect(size(4)).toEqual({ width: 230, height: 154 })
    expect(ops.filter((o) => o.fill)).toHaveLength(2)
    expect(ops.filter((o) => 'part' in o.target).map((o) => o.target)).toEqual([
      { part: layout, el: expect.any(String) },
    ])
    expect(apply().failures).toBeUndefined()
    opened = await openPptx(await savePptx(opened))
    const made = [...media(opened).values()].map((b) => [...Buffer.from(b, 'base64')])
    expect(made.map((b) => b[0]).sort()).toEqual([1, 2, 3, 4])
    expect(made.every((b) => b.length === 4)).toBe(true)
    const els = opened.deck.slides[0]!.elements
    const oval = els.find((e) => e.type === 'shape' && fillRef(e))!
    expect([...opened.archive.readBytes(fillRef(oval)!)!][0]).toBe(2)
    // only the part the fill points at changed: it is still stretched over the shape
    expect(oval.anchor.originalXml).toMatch(
      /<a:blipFill rotWithShape="1"><a:blip r:embed="[^"]+"\/><a:stretch><a:fillRect\/><\/a:stretch><\/a:blipFill>/,
    )
    const member = (els.find((e) => e.type === 'group') as GroupElement).children.find(fillRef)
    expect([...opened.archive.readBytes(fillRef(member)!)!][0]).toBe(3)
    const onLayout = parseMasterPart(opened.archive, layout)!.elements.find(
      (e): e is PictureElement => e.type === 'picture',
    )!
    expect([...opened.archive.readBytes(onLayout.mediaRef)!]).toEqual([4, 230, 154, 0])
    // the cropped area of the slide's picture went with it
    const pic = els.find((e): e is PictureElement => e.type === 'picture')!
    expect(pic.srcRect).toBeUndefined()
    expect([...opened.archive.readBytes(pic.mediaRef)!]).toEqual([1, 230, 192, 1])
  })

  it('Selected pictures only leaves every other part, and the layout, byte for byte', async () => {
    const { opened, layout } = await deck()
    const before = media(opened)
    const layoutXml = opened.archive.readText(layout)
    const pic = opened.deck.slides[0]!.elements.find((e) => e.type === 'picture')!
    const { ops, apply } = run(opened, { ppi: 96, sourceIds: [pic.id] })
    expect(ops).toHaveLength(1)
    expect(apply().applied).toBe(true)
    const after = media(opened)
    const kept = [...before].filter(([path, bytes]) => after.get(path) === bytes)
    expect(kept).toHaveLength(3)
    expect(after.size).toBe(4)
    expect(opened.archive.readText(layout)).toBe(layoutXml)
  })
})

describe('Compress Pictures on a part a picture and a fill share', () => {
  /** a rectangle filled with the image, then a picture of the same image */
  async function shared(): Promise<OpenedPptx> {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const offset = { x: 0, y: 0, cx: 3 * INCH, cy: 2 * INCH }
    const box = addElement(slide, { kind: 'rect', offset }).id
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setImageFill',
          target: { slide: 0, el: box },
          source: { bytes: image(1), ext: 'png' },
        },
        { op: 'addPicture', target: { slide: 0 }, bytes: image(1), ext: 'png', offset },
      ],
    })
    expect(r.failures).toBeUndefined()
    return openPptx(await savePptx(opened))
  }

  it("keeps the picture's image effects though the fill comes first", async () => {
    const opened = await shared()
    const els = opened.deck.slides[0]!.elements
    expect(els.map((e) => e.type)).toEqual(['shape', 'picture'])
    ;(els[1] as PictureElement).layerBurnt = true
    const { ops } = run(opened, { ppi: 96, sourceIds: els.map((e) => e.id) })
    expect(ops.map((o) => [o.fill, o.keepEffects])).toEqual([
      [true, undefined],
      [undefined, true],
    ])
  })

  it('a fill that is also linked to a file loses the link with its old image', async () => {
    const opened = await shared()
    const box = opened.deck.slides[0]!.elements[0]!
    box.anchor.originalXml = box.anchor.originalXml.replace(
      /<a:blip r:embed="([^"]+)"\/>/,
      '<a:blip r:link="rId77" r:embed="$1"/>',
    )
    expect(box.anchor.originalXml).toContain('r:link="rId77"')
    const { ops, apply } = run(opened, { ppi: 96, sourceIds: [box.id] })
    expect(ops).toHaveLength(1)
    expect(apply().failures).toBeUndefined()
    const xml = opened.deck.slides[0]!.elements[0]!.anchor.originalXml
    expect(xml).not.toContain('r:link')
    expect(xml).toMatch(/<a:blipFill[^>]*><a:blip r:embed="[^"]+"\/><a:stretch>/)
  })
})

describe('Compress Pictures, High Fidelity and Use Original Quality', () => {
  it('only cuts the cropped area away, at the resolution the picture has', async () => {
    const { opened, layout } = await deck()
    const before = media(opened)
    const layoutXml = opened.archive.readText(layout)
    const { ops, apply } = run(opened, { ppi: null })
    // PowerPoint: the cropped picture becomes 2400 x 2000, nothing else is rewritten
    expect(calls).toEqual([
      {
        from: 1,
        plan: {
          crop: { x: 600, y: 0, width: 2400, height: 2000 },
          size: { width: 2400, height: 2000 },
        },
      },
    ])
    expect(ops).toHaveLength(1)
    expect(apply().applied).toBe(true)
    const after = media(opened)
    expect([...before].filter(([path, bytes]) => after.get(path) === bytes)).toHaveLength(3)
    expect(opened.archive.readText(layout)).toBe(layoutXml)
  })

  it('does nothing when cropped areas are kept', async () => {
    const { opened } = await deck()
    expect(run(opened, { ppi: null, deleteCropped: false }).ops).toHaveLength(0)
    expect(calls).toHaveLength(0)
  })

  it('Use Original Quality makes the same cut', async () => {
    const { opened } = await deck()
    run(opened, { ppi: null, original: true })
    expect(calls).toHaveLength(1)
    expect(calls[0]!.plan.size).toEqual({ width: 2400, height: 2000 })
  })

  it('the sizes PowerPoint makes at Email come from the frame and the crop', () => {
    const natural = { width: 3000, height: 2000 }
    const plan = (cx: number, cy: number, l = 0) =>
      compressPlan(natural, { cx: cx * INCH, cy: cy * INCH }, { l, t: 0, r: 0, b: 0 }, 96, true)!
    expect(plan(2.4, 2, 0.2).size).toEqual({ width: 230, height: 192 })
    expect(plan(3, 2).size).toEqual({ width: 288, height: 192 })
    expect(plan(2.4, 1.6).size).toEqual({ width: 230, height: 154 })
  })
})
