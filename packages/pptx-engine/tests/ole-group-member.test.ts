/** An embedded object that is a member of a group: read, written back, deleted, copied and ungrouped. */
import { describe, it, expect } from 'vitest'
import JSZip from 'jszip'
import { validatePptx, xmllintAvailable } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import {
  addOleObject,
  copyGroupMemberData,
  createBlankPptx,
  deleteElement,
  deleteGroupMember,
  duplicateSlide,
  findOleObject,
  oleShowsContent,
  openPptx,
  pasteElements,
  pasteGroupMembers,
  readOlePackage,
  savePptx,
  setOleObjectData,
  solidPng,
  ungroupElement,
  type GroupElement,
  type NewOleObjectOptions,
  type OpenedPptx,
  type PassthroughElement,
} from '../src/index'

const schemaGate = xmllintAvailable() || !!process.env.CI
const SLIDE = 'ppt/slides/slide1.xml'
const FILE = new Uint8Array([0x50, 0x4b, 3, 4, 1, 2, 3])
const EDITED = new Uint8Array([0x50, 0x4b, 3, 4, 9, 9])
const OLE2 = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
const BOX = { x: 1000000, y: 500000, cx: 1000000, cy: 500000 }
const FRAME = /<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const NOTE =
  '<p:sp><p:nvSpPr><p:cNvPr id="51" name="Note"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="500000" cy="500000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>kept</a:t></a:r></a:p></p:txBody></p:sp>'

const group = (id: number, xfrm: string, members: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Group ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr><a:xfrm>${xfrm}</a:xfrm></p:grpSpPr>${members}</p:grpSp>`

/**
 * A deck whose one object sits in a group shown at twice its members' size, beside a
 * shape; with `nested` the object is in a group of its own inside that one.
 */
async function groupedDeck(
  object: Partial<NewOleObjectOptions> = {},
  nested = false,
  foreign = false,
): Promise<Uint8Array> {
  const opened = await openPptx(await createBlankPptx())
  addOleObject(opened, 0, {
    bytes: FILE,
    ext: 'docx',
    icon: solidPng(8, 4, [10, 20, 30]),
    offset: BOX,
    content: { cx: 2000000, cy: 1000000 },
    ...object,
  })
  const zip = await JSZip.loadAsync(await savePptx(opened))
  const xml = await zip.file(SLIDE)!.async('string')
  const own = `<a:off x="${BOX.x}" y="${BOX.y}"/><a:ext cx="${BOX.cx}" cy="${BOX.cy}"/>`
  const wrapped = xml.replace(FRAME, (written) => {
    // as another application stores it: the bare object in mc:Choice, the one with the picture in mc:Fallback
    const frame = foreign
      ? written.replace(
          /(<p:oleObj\b[^>]*>)<p:embed\/>(<p:pic>[\s\S]*?<\/p:pic>)<\/p:oleObj>/,
          (_, tag: string, pic: string) =>
            `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:v="urn:schemas-microsoft-com:vml" Requires="v">` +
            `${tag}<p:embed/></p:oleObj></mc:Choice>` +
            `<mc:Fallback>${tag}<p:embed/>${pic}</p:oleObj></mc:Fallback></mc:AlternateContent>`,
        )
      : written
    return group(
      50,
      '<a:off x="1000" y="2000"/><a:ext cx="4000000" cy="2000000"/><a:chOff x="0" y="0"/><a:chExt cx="2000000" cy="1000000"/>',
      NOTE +
        (nested
          ? group(52, `${own}${own.replace('a:off', 'a:chOff').replace('a:ext', 'a:chExt')}`, frame)
          : frame),
    )
  })
  expect(wrapped).not.toBe(xml)
  if (foreign) expect(wrapped).toContain('<mc:Fallback>')
  zip.file(SLIDE, wrapped)
  return zip.generateAsync({ type: 'uint8array' })
}

const slideXml = async (saved: Uint8Array, path = SLIDE) =>
  (await JSZip.loadAsync(saved)).file(path)!.async('string')

const top = (opened: OpenedPptx, slide = 0) =>
  opened.deck.slides[slide]!.elements.find((e) => e.type === 'group') as GroupElement

/** The object of the slide's group, with the slide it is on. */
function member(opened: OpenedPptx, at = 0) {
  const slide = opened.deck.slides[at]!
  const leaf = (g: GroupElement): PassthroughElement =>
    g.children.flatMap((c) =>
      c.type === 'group' ? [leaf(c)] : c.type === 'passthrough' ? [c] : [],
    )[0]!
  return { slide, el: leaf(top(opened, at)) }
}

const parts = (opened: OpenedPptx, dir: string) =>
  [...opened.archive.entries.keys()].filter((p) => p.includes(dir)).sort()

describe.each([
  ['a group', false],
  ['a group inside a group', true],
])('an embedded object in %s', (_name, nested) => {
  it('hands out its file and says how it is shown', async () => {
    const opened = await openPptx(await groupedDeck({}, nested))
    const { slide, el } = member(opened)
    expect(el.kind).toBe('ole')
    expect(el.previewPicture?.mediaRef).toBeTruthy()
    expect(readOlePackage(opened, slide, el)).toEqual({ bytes: FILE, ext: 'docx' })
    expect(oleShowsContent(el, slide)).toBe(true)
    const icon = await openPptx(await groupedDeck({ content: undefined }, nested))
    const shown = member(icon)
    expect(oleShowsContent(shown.el, shown.slide)).toBe(false)
  })

  it('is found by its own reference, with the group to name beside it', async () => {
    const opened = await openPptx(await groupedDeck({}, nested))
    const { slide, el } = member(opened)
    for (const ref of [el.id, `e_${el.nvId}`]) {
      expect(findOleObject(slide, ref)).toEqual({ el, ref: `e_${el.nvId}`, group: top(opened).id })
    }
    expect(findOleObject(slide, 'e_51')).toBeNull()
  })

  it('takes its edited file and a picture of the same size, and nothing else in the slide changes', async () => {
    const start = await groupedDeck({}, nested)
    const opened = await openPptx(start)
    const { slide, el } = member(opened)
    const preview = { png: solidPng(4, 4, [9, 9, 9]), cx: 2000000, cy: 1000000 }
    const media = parts(opened, '/media/')
    expect(setOleObjectData(opened, slide, el, EDITED, preview)).toBe(true)
    expect(parts(opened, '/media/')).toHaveLength(media.length)
    expect(parts(opened, '/media/')).not.toEqual(media)

    const saved = await savePptx(opened)
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])
    const [before, after] = [await slideXml(start), await slideXml(saved)]
    expect(after.replace(FRAME, '')).toBe(before.replace(FRAME, ''))
    const blip = /<a:blip r:embed="(rId\d+)"\/>/
    expect(FRAME.exec(after)![0].replace(blip, '')).toBe(FRAME.exec(before)![0].replace(blip, ''))
    expect(blip.exec(after)![1]).not.toBe(blip.exec(before)![1])

    const reopened = await openPptx(saved)
    const now = member(reopened)
    expect(readOlePackage(reopened, now.slide, now.el)?.bytes).toEqual(EDITED)
    expect(new Uint8Array(reopened.archive.entries.get(now.el.previewPicture!.mediaRef!)!)).toEqual(
      new Uint8Array(preview.png),
    )
    expect(parts(reopened, 'embeddings/')).toEqual(['ppt/embeddings/Microsoft_Word_Document.docx'])
  })

  it('grows with a larger picture at the scale it had, and the groups above are drawn around it', async () => {
    const start = await groupedDeck({}, nested)
    const opened = await openPptx(start)
    const { slide, el } = member(opened)
    const preview = { png: solidPng(4, 8, [9, 9, 9]), cx: 2000000, cy: 2000000 }
    expect(setOleObjectData(opened, slide, el, EDITED, preview)).toBe(true)
    const saved = await savePptx(opened)
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])
    const after = await slideXml(saved)
    expect(after).toContain(NOTE)
    expect(FRAME.exec(after)![0]).toContain(
      `<p:xfrm><a:off x="${BOX.x}" y="${BOX.y}"/><a:ext cx="1000000" cy="1000000"/></p:xfrm>`,
    )
    const reopened = await openPptx(saved)
    const grp = top(reopened)
    // members keep their place on the slide: the frame is taller by the growth at the group's scale
    expect(grp.transform.offset).toEqual({ x: 1000, y: 2000, cx: 4000000, cy: 3000000 })
    expect(grp.childOffset).toEqual({ x: 0, y: 0, cx: 2000000, cy: 1500000 })
    if (nested) {
      const inner = grp.children.find((c) => c.type === 'group') as GroupElement
      expect(inner.transform.offset).toEqual({ ...BOX, cy: 1000000 })
      expect(inner.childOffset).toEqual({ ...BOX, cy: 1000000 })
    }
    expect(member(reopened).el.transform.offset).toEqual({ ...BOX, cy: 1000000 })
  })

  it('shown as an icon takes its file and keeps the slide as it was', async () => {
    const start = await groupedDeck({ content: undefined }, nested)
    const opened = await openPptx(start)
    const { slide, el } = member(opened)
    const preview = { png: solidPng(4, 4, [9, 9, 9]), cx: 2000000, cy: 1000000 }
    expect(setOleObjectData(opened, slide, el, EDITED, preview)).toBe(true)
    expect(setOleObjectData(opened, slide, el, EDITED, preview)).toBe(false)
    const saved = await savePptx(opened)
    expect(await slideXml(saved)).toBe(await slideXml(start))
    const reopened = await openPptx(saved)
    const now = member(reopened)
    expect(readOlePackage(reopened, now.slide, now.el)?.bytes).toEqual(EDITED)
    expect(parts(reopened, '/media/')).toEqual(parts(await openPptx(start), '/media/'))
  })

  it('a Package object takes its compound file back', async () => {
    const bin = new Uint8Array([...OLE2, 1])
    const start = await groupedDeck({ bytes: bin, ext: 'bin', content: undefined }, nested)
    const opened = await openPptx(start)
    const { slide, el } = member(opened)
    expect(readOlePackage(opened, slide, el)).toEqual({ bytes: bin, ext: 'bin' })
    expect(setOleObjectData(opened, slide, el, FILE)).toBe(false)
    const next = new Uint8Array([...OLE2, 2, 3])
    expect(setOleObjectData(opened, slide, el, next)).toBe(true)
    const saved = await savePptx(opened)
    expect(await slideXml(saved)).toBe(await slideXml(start))
    const reopened = await openPptx(saved)
    const now = member(reopened)
    expect(readOlePackage(reopened, now.slide, now.el)).toEqual({ bytes: next, ext: 'bin' })
  })

  it('is redrawn on a duplicated slide too, and when the edit comes from a top-level copy of it', async () => {
    const opened = await openPptx(await groupedDeck({}, nested))
    duplicateSlide(opened, 0)
    const first = member(opened, 0)
    const copied = copyGroupMemberData(opened, first.slide, top(opened).id, first.el.id)!
    expect(pasteElements(opened, 0, [copied], { dx: 0, dy: 0 })).toBeTruthy()
    const lifted = opened.deck.slides[0]!.elements.at(-1)!
    // the member copied out stands where it stood on the slide, at the group's scale
    expect(lifted.transform.offset).toEqual({ x: 2001000, y: 1002000, cx: 2000000, cy: 1000000 })
    expect(readOlePackage(opened, opened.deck.slides[0]!, lifted)?.bytes).toEqual(FILE)

    const preview = { png: solidPng(4, 4, [9, 9, 9]), cx: 2000000, cy: 1000000 }
    expect(setOleObjectData(opened, opened.deck.slides[0]!, lifted, EDITED, preview)).toBe(true)
    const saved = await savePptx(opened)
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])
    const reopened = await openPptx(saved)
    const pictures = [0, 1].map((at) => member(reopened, at).el.previewPicture?.mediaRef)
    const own = (reopened.deck.slides[0]!.elements.at(-1) as PassthroughElement).previewPicture
    expect(pictures).toEqual([own!.mediaRef, own!.mediaRef])
    expect(parts(reopened, '/media/')).toHaveLength(1)
    expect(parts(reopened, 'embeddings/')).toHaveLength(1)
    for (const at of [0, 1]) {
      const now = member(reopened, at)
      expect(readOlePackage(reopened, now.slide, now.el)?.bytes).toEqual(EDITED)
    }
  })

  it('a copy pasted into its group holds the file, and a write-back redraws both', async () => {
    const opened = await openPptx(await groupedDeck({}, nested))
    const { slide, el } = member(opened)
    const copied = copyGroupMemberData(opened, slide, top(opened).id, el.id)!
    const pasted = pasteGroupMembers(opened, 0, top(opened).id, [copied], { dx: 10000, dy: 10000 })!
    expect(pasted.elementIds).toHaveLength(1)
    const again = findOleObject(pasted.slide, pasted.elementIds[0]!)!
    expect(again.group).toBe(pasted.groupId)
    expect(readOlePackage(opened, pasted.slide, again.el)?.bytes).toEqual(FILE)
    const preview = { png: solidPng(4, 4, [9, 9, 9]), cx: 2000000, cy: 1000000 }
    expect(setOleObjectData(opened, pasted.slide, again.el, EDITED, preview)).toBe(true)
    const saved = await savePptx(opened)
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])
    const blips = [...(await slideXml(saved)).matchAll(/<a:blip r:embed="(rId\d+)"\/>/g)]
    expect(blips).toHaveLength(2)
    expect(blips[0]![1]).toBe(blips[1]![1])
    expect(parts(await openPptx(saved), '/media/')).toHaveLength(1)
  })

  it('leaves no file or picture behind when it is deleted, alone or with its group', async () => {
    for (const whole of [false, true]) {
      const opened = await openPptx(await groupedDeck({}, nested))
      const { slide, el } = member(opened)
      if (whole) expect(deleteElement(opened, slide, top(opened).id)).toBe(true)
      else expect(deleteGroupMember(opened, slide, top(opened).id, el.id)).toBe(true)
      const saved = await savePptx(opened)
      if (schemaGate) expect(await validatePptx(saved)).toEqual([])
      const reopened = await openPptx(saved)
      expect(parts(reopened, 'embeddings/')).toEqual([])
      expect(parts(reopened, '/media/')).toEqual([])
      const rels = await slideXml(saved, 'ppt/slides/_rels/slide1.xml.rels')
      expect(rels).not.toMatch(/relationships\/(package|image)"/)
      if (!whole) expect(await slideXml(saved)).toContain(NOTE)
    }
  })
})

describe('an object another application stored as mc:Choice and mc:Fallback, in a group inside a group', () => {
  it('takes the edited file and the new picture in both branches, and the rest of the slide stays', async () => {
    const start = await groupedDeck({}, true, true)
    const opened = await openPptx(start)
    const { slide, el } = member(opened)
    expect(readOlePackage(opened, slide, el)).toEqual({ bytes: FILE, ext: 'docx' })
    const preview = { png: solidPng(4, 8, [9, 9, 9]), cx: 2000000, cy: 1000000 }
    expect(setOleObjectData(opened, slide, el, EDITED, preview)).toBe(true)
    const saved = await savePptx(opened)
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])
    const [before, after] = [await slideXml(start), await slideXml(saved)]
    expect(after.replace(FRAME, '')).toBe(before.replace(FRAME, ''))
    const blip = /<a:blip r:embed="(rId\d+)"\/>/
    expect(FRAME.exec(after)![0].replace(blip, '')).toBe(FRAME.exec(before)![0].replace(blip, ''))
    const reopened = await openPptx(saved)
    const now = member(reopened)
    expect(readOlePackage(reopened, now.slide, now.el)?.bytes).toEqual(EDITED)
    expect(new Uint8Array(reopened.archive.entries.get(now.el.previewPicture!.mediaRef!)!)).toEqual(
      new Uint8Array(preview.png),
    )
  })
})

describe('ungrouping', () => {
  it('leaves the object on the slide with its file, found by the same reference and still written back', async () => {
    const opened = await openPptx(await groupedDeck())
    const ref = `e_${member(opened).el.nvId}`
    const slide = ungroupElement(opened, 0, top(opened).id)!
    const found = findOleObject(slide, ref)!
    expect(found.group).toBeUndefined()
    expect(found.el.transform.offset).toEqual({ x: 2001000, y: 1002000, cx: 2000000, cy: 1000000 })
    expect(readOlePackage(opened, slide, found.el)?.bytes).toEqual(FILE)
    const preview = { png: solidPng(4, 4, [9, 9, 9]), cx: 2000000, cy: 1000000 }
    expect(setOleObjectData(opened, slide, found.el, EDITED, preview)).toBe(true)
    const saved = await savePptx(opened)
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])
    const reopened = await openPptx(saved)
    const now = findOleObject(reopened.deck.slides[0]!, ref)!
    expect(readOlePackage(reopened, reopened.deck.slides[0]!, now.el)?.bytes).toEqual(EDITED)
    expect(now.el.transform.offset).toEqual({ x: 2001000, y: 1002000, cx: 2000000, cy: 1000000 })
  })
})
