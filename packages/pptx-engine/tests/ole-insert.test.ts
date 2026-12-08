import { describe, it, expect } from 'vitest'
import JSZip from 'jszip'
import { validatePptx, xmllintAvailable } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import {
  addOleObject,
  blankOlePackage,
  createBlankPptx,
  deleteElement,
  duplicateSlide,
  oleShowsContent,
  openPptx,
  readOlePackage,
  savePptx,
  setOleObjectData,
  solidPng,
  NEW_OLE_EXTS,
  type PassthroughElement,
} from '../src/index'

const schemaGate = xmllintAvailable() || !!process.env.CI
const OFF = { x: 914400, y: 914400, cx: 914400, cy: 762000 }
const FILE = new Uint8Array([0x50, 0x4b, 3, 4, 1, 2, 3])
const patchedXml = (el: { anchor: { originalXml: string } }) => el.anchor.originalXml

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const SPID = '_x0000_s1026'
const VML_PATH = 'ppt/drawings/vmlDrawing1.vml'
const VML_SHAPE = (id: string, relid: string) =>
  `<v:shape id="${id}" type="#_x0000_t75" style='position:absolute;width:72pt;height:36pt'><v:imagedata o:relid="${relid}" o:title=""/></v:shape>`

/**
 * A saved deck with its one object rewritten the way another application stores it:
 * mc:Choice holds the bare p:oleObj and mc:Fallback the one with the picture. With
 * `vml` the Choice names a legacy VML shape that draws a picture of its own.
 */
async function foreignForm(saved: Uint8Array, vml?: { shapes?: string }): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(saved)
  const path = 'ppt/slides/slide1.xml'
  const xml = await zip.file(path)!.async('string')
  const wrapped = xml.replace(
    /(<p:oleObj\b[^>]*>)<p:embed\/>(<p:pic>[\s\S]*?<\/p:pic>)<\/p:oleObj>/,
    (_, tag: string, pic: string) =>
      `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:v="urn:schemas-microsoft-com:vml" Requires="v">` +
      `${vml ? tag.replace('<p:oleObj ', `<p:oleObj spid="${SPID}" `) : tag}<p:embed/></p:oleObj></mc:Choice>` +
      `<mc:Fallback>${tag}<p:embed/>${pic}</p:oleObj></mc:Fallback></mc:AlternateContent>`,
  )
  expect(wrapped).not.toBe(xml)
  zip.file(path, wrapped)
  if (vml) {
    const relsPath = 'ppt/slides/_rels/slide1.xml.rels'
    const rels = await zip.file(relsPath)!.async('string')
    zip.file(
      relsPath,
      rels.replace(
        '</Relationships>',
        '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>',
      ),
    )
    zip.file(
      VML_PATH,
      `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">${VML_SHAPE(SPID, 'rId1')}${vml.shapes ?? ''}</xml>`,
    )
    zip.file('ppt/media/legacy1.png', solidPng(2, 2, [5, 5, 5]))
    zip.file(
      'ppt/drawings/_rels/vmlDrawing1.vml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/legacy1.png"/></Relationships>',
    )
    const types = await zip.file('[Content_Types].xml')!.async('string')
    zip.file(
      '[Content_Types].xml',
      types.replace(
        '</Types>',
        '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/></Types>',
      ),
    )
  }
  return zip.generateAsync({ type: 'uint8array' })
}

async function contentObjectDeck(): Promise<Uint8Array> {
  const opened = await openPptx(await createBlankPptx())
  addOleObject(opened, 0, {
    bytes: FILE,
    ext: 'docx',
    icon: solidPng(8, 4, [10, 20, 30]),
    offset: { x: 100, y: 200, cx: 1000000, cy: 500000 },
    content: { cx: 2000000, cy: 1000000 },
  })
  return savePptx(opened)
}

describe('addOleObject', () => {
  it('embeds the file as a package part shown as an icon and reads it back', async () => {
    const opened = await openPptx(await createBlankPptx())
    const r = addOleObject(opened, 0, {
      bytes: FILE,
      ext: 'docx',
      icon: solidPng(8, 8, [200, 200, 200]),
      offset: OFF,
    })
    expect(r).not.toBeNull()
    const saved = await savePptx(opened)
    const zip = await JSZip.loadAsync(saved)
    expect(
      new Uint8Array(
        await zip.file('ppt/embeddings/Microsoft_Word_Document.docx')!.async('uint8array'),
      ),
    ).toEqual(FILE)
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    expect(xml).toMatch(
      /<p:oleObj [^>]*showAsIcon="1" r:id="rId\d+"[^>]* progId="Word.Document.12">/,
    )
    expect(await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string')).toContain(
      'relationships/package" Target="../embeddings/Microsoft_Word_Document.docx"',
    )
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('Extension="docx"')
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])

    const reopened = await openPptx(saved)
    const slide = reopened.deck.slides[0]!
    const el = slide.elements.at(-1) as PassthroughElement
    expect(el.kind).toBe('ole')
    expect(el.previewPicture?.mediaRef).toBeTruthy()
    expect(readOlePackage(reopened, slide, el)).toEqual({ bytes: FILE, ext: 'docx' })
  })

  it('a second object of the kind gets its own part, and deleting one removes its part', async () => {
    const opened = await openPptx(await createBlankPptx())
    const icon = solidPng(8, 8, [200, 200, 200])
    addOleObject(opened, 0, { bytes: FILE, ext: 'xlsx', icon, offset: OFF })
    const second = addOleObject(opened, 0, { bytes: FILE, ext: 'xlsx', icon, offset: OFF })!
    const parts = () => [...opened.archive.entries.keys()].filter((p) => p.includes('embeddings/'))
    expect(parts().sort()).toEqual([
      'ppt/embeddings/Microsoft_Excel_Worksheet.xlsx',
      'ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx',
    ])
    expect(deleteElement(opened, second.slide, second.elementId)).toBe(true)
    expect(parts()).toEqual(['ppt/embeddings/Microsoft_Excel_Worksheet.xlsx'])
  })

  it('does not hand out an object whose part is not the Office file its progId names', async () => {
    const opened = await openPptx(await createBlankPptx())
    const r = addOleObject(opened, 0, {
      bytes: FILE,
      ext: 'docx',
      icon: solidPng(8, 8, [200, 200, 200]),
      offset: OFF,
    })!
    const el = r.slide.elements.find((e) => e.id === r.elementId)!
    el.anchor.originalXml = el.anchor.originalXml.replace('Word.Document.12', 'Package')
    expect(readOlePackage(opened, r.slide, el)).toBeNull()
  })

  it('a 97-2003 file sits behind an oleObject relationship, a macro-enabled one is a package, and both validate', async () => {
    const opened = await openPptx(await createBlankPptx())
    const icon = solidPng(8, 8, [200, 200, 200])
    const xls = addOleObject(opened, 0, { bytes: FILE, ext: 'xls', icon, offset: OFF })!
    addOleObject(opened, 0, { bytes: FILE, ext: 'pptm', icon, offset: OFF })
    const saved = await savePptx(opened)
    const zip = await JSZip.loadAsync(saved)
    const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string')
    expect(rels).toContain(
      'relationships/oleObject" Target="../embeddings/Microsoft_Excel_97-2003_Worksheet.xls"',
    )
    expect(rels).toContain(
      'relationships/package" Target="../embeddings/Microsoft_PowerPoint_Macro-Enabled_Presentation.pptm"',
    )
    const types = await zip.file('[Content_Types].xml')!.async('string')
    expect(types).toContain('Extension="xls" ContentType="application/vnd.ms-excel"')
    expect(types).toContain(
      'Extension="pptm" ContentType="application/vnd.ms-powerpoint.presentation.macroEnabled.12"',
    )
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    expect(xml).toContain('progId="Excel.Sheet.8"')
    expect(xml).toContain('progId="PowerPoint.ShowMacroEnabled.12"')
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])

    const reopened = await openPptx(saved)
    const slide = reopened.deck.slides[0]!
    expect(slide.elements.slice(-2).map((el) => readOlePackage(reopened, slide, el)?.ext)).toEqual([
      'xls',
      'pptm',
    ])
    expect(deleteElement(opened, xls.slide, xls.elementId)).toBe(true)
    expect([...opened.archive.entries.keys()].filter((p) => p.endsWith('.xls'))).toEqual([])
  })

  it('makes an empty document, workbook and presentation that open as packages', async () => {
    for (const ext of NEW_OLE_EXTS) {
      const zip = await JSZip.loadAsync(await blankOlePackage(ext))
      const root = await zip.file('_rels/.rels')!.async('string')
      const main = /officeDocument" Target="([^"]+)"/.exec(root)![1]!
      expect(zip.file(main), ext).not.toBeNull()
      const types = await zip.file('[Content_Types].xml')!.async('string')
      expect(types, ext).toContain(`PartName="/${main}"`)
    }
    const deck = await openPptx(await blankOlePackage('pptx'))
    expect(deck.deck.slides).toHaveLength(1)
  })

  it('takes the copy its app saved in place of the embedded file, and keeps it through a save', async () => {
    const opened = await openPptx(await createBlankPptx())
    const r = addOleObject(opened, 0, {
      bytes: await blankOlePackage('docx'),
      ext: 'docx',
      icon: solidPng(8, 8, [200, 200, 200]),
      offset: OFF,
    })!
    const el = () => r.slide.elements.find((e) => e.id === r.elementId)!
    const edited = new Uint8Array([0x50, 0x4b, 3, 4, 9, 9, 9, 9])
    expect(setOleObjectData(opened, r.slide, el(), edited)).toBe(true)
    // the same bytes again change nothing; an empty file is a failed save, not an edit
    expect(setOleObjectData(opened, r.slide, el(), edited)).toBe(false)
    expect(setOleObjectData(opened, r.slide, el(), new Uint8Array())).toBe(false)
    const reopened = await openPptx(await savePptx(opened))
    const slide = reopened.deck.slides[0]!
    expect(readOlePackage(reopened, slide, slide.elements.at(-1)!)).toEqual({
      bytes: edited,
      ext: 'docx',
    })
    expect([...reopened.archive.entries.keys()].filter((p) => p.includes('embeddings/'))).toEqual([
      'ppt/embeddings/Microsoft_Word_Document.docx',
    ])
  })

  it('an object shown as content is written without showAsIcon and keeps its picture size apart from the frame', async () => {
    const opened = await openPptx(await createBlankPptx())
    const r = addOleObject(opened, 0, {
      bytes: FILE,
      ext: 'xlsx',
      icon: solidPng(8, 4, [10, 20, 30]),
      offset: { x: 100, y: 200, cx: 1000000, cy: 500000 },
      content: { cx: 2000000, cy: 1000000 },
    })!
    expect(oleShowsContent(r.slide.elements.find((e) => e.id === r.elementId)!)).toBe(true)
    const saved = await savePptx(opened)
    const xml = await (await JSZip.loadAsync(saved)).file('ppt/slides/slide1.xml')!.async('string')
    const tag = /<p:oleObj [^>]*>/.exec(xml)![0]
    expect(tag).not.toContain('showAsIcon')
    expect(tag).toContain('imgW="2000000" imgH="1000000" progId="Excel.Sheet.12"')
    expect(xml).toMatch(/<p:oleObj [^>]*><p:embed\/><p:pic>[\s\S]*<a:blip r:embed="rId\d+"\/>/)
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])
    const reopened = await openPptx(saved)
    const el = reopened.deck.slides[0]!.elements.at(-1) as PassthroughElement
    expect(el.previewPicture?.mediaRef).toBeTruthy()
    expect(oleShowsContent(el)).toBe(true)
  })

  it('a write-back redraws an object shown as content at the scale it had, and leaves an icon alone', async () => {
    const opened = await openPptx(await createBlankPptx())
    const half = { x: 100, y: 200, cx: 1000000, cy: 500000 }
    addOleObject(opened, 0, {
      bytes: FILE,
      ext: 'docx',
      icon: solidPng(8, 4, [10, 20, 30]),
      offset: half,
      content: { cx: 2000000, cy: 1000000 },
    })
    addOleObject(opened, 0, {
      bytes: FILE,
      ext: 'xlsx',
      icon: solidPng(8, 8, [200, 200, 200]),
      offset: OFF,
    })
    const preview = { png: solidPng(6, 9, [1, 2, 3]), cx: 3000000, cy: 4000000 }
    const edited = new Uint8Array([0x50, 0x4b, 3, 4, 7])
    const slide = () => opened.deck.slides[0]!
    const media = () => [...opened.archive.entries.keys()].filter((p) => p.includes('/media/'))
    const before = media()
    expect(setOleObjectData(opened, slide(), slide().elements.at(-2)!, edited, preview)).toBe(true)
    expect(setOleObjectData(opened, slide(), slide().elements.at(-1)!, edited, preview)).toBe(true)
    // the content picture was swapped for the new one; the icon's stayed
    expect(media()).toHaveLength(before.length)
    expect(media()).not.toEqual(before)

    const saved = await savePptx(opened)
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])
    const zip = await JSZip.loadAsync(saved)
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const frames = xml.split('<p:graphicFrame>').slice(1)
    expect(frames[0]).toContain('imgW="3000000" imgH="4000000"')
    expect(frames[0]).toContain('<a:off x="100" y="200"/><a:ext cx="1500000" cy="2000000"/>')
    expect(frames[0]!.match(/<a:ext cx="1500000" cy="2000000"\/>/g)).toHaveLength(2)
    expect(frames[1]).toContain('showAsIcon="1"')
    expect(frames[1]).toContain(`<a:ext cx="${OFF.cx}" cy="${OFF.cy}"/>`)
    const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string')
    expect(rels.match(/relationships\/image"/g)).toHaveLength(2)

    const reopened = await openPptx(saved)
    const shown = reopened.deck.slides[0]!.elements.at(-2) as PassthroughElement
    expect(shown.transform?.offset).toMatchObject({ x: 100, y: 200, cx: 1500000, cy: 2000000 })
    expect(new Uint8Array(reopened.archive.entries.get(shown.previewPicture!.mediaRef!)!)).toEqual(
      new Uint8Array(preview.png),
    )
    expect(readOlePackage(reopened, reopened.deck.slides[0]!, shown)?.bytes).toEqual(edited)
  })

  it('a moved object shown as content stays where it was put when its picture is redrawn', async () => {
    const opened = await openPptx(await createBlankPptx())
    const r = addOleObject(opened, 0, {
      bytes: FILE,
      ext: 'pptx',
      icon: solidPng(8, 4, [10, 20, 30]),
      offset: { x: 100, y: 200, cx: 1000000, cy: 500000 },
      content: { cx: 1000000, cy: 500000 },
    })!
    const el = r.slide.elements.find((e) => e.id === r.elementId)!
    el.transform = { ...el.transform!, offset: { x: 7000, y: 8000, cx: 2000000, cy: 1000000 } }
    el.dirtyTransform = true
    const preview = { png: solidPng(4, 4, [9, 9, 9]), cx: 1000000, cy: 1000000 }
    expect(
      setOleObjectData(opened, r.slide, el, new Uint8Array([0x50, 0x4b, 3, 4, 5]), preview),
    ).toBe(true)
    const now = opened.deck.slides[0]!.elements.at(-1)!
    expect(now.transform?.offset).toEqual({ x: 7000, y: 8000, cx: 2000000, cy: 2000000 })
  })

  it('any other file goes in as a Package object behind an oleObject relationship, icon only', async () => {
    const opened = await openPptx(await createBlankPptx())
    const bin = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 1, 2, 3])
    const icon = solidPng(8, 8, [200, 200, 200])
    expect(
      addOleObject(opened, 0, { bytes: bin, ext: 'bin', icon, offset: OFF, content: OFF }),
    ).toBeNull()
    const r = addOleObject(opened, 0, { bytes: bin, ext: 'bin', icon, offset: OFF })!
    const saved = await savePptx(opened)
    const zip = await JSZip.loadAsync(saved)
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    expect(xml).toMatch(/<p:oleObj [^>]*showAsIcon="1"[^>]* progId="Package">/)
    expect(await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string')).toContain(
      'relationships/oleObject" Target="../embeddings/oleObject.bin"',
    )
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain(
      'Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"',
    )
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])

    const reopened = await openPptx(saved)
    const slide = reopened.deck.slides[0]!
    const el = slide.elements.at(-1)!
    expect(readOlePackage(reopened, slide, el)).toEqual({ bytes: bin, ext: 'bin' })
    // what it holds is a compound file: anything else is not taken, and its icon stays
    expect(setOleObjectData(reopened, slide, el, new Uint8Array([1, 2, 3]))).toBe(false)
    const media = () => [...reopened.archive.entries.keys()].filter((p) => p.includes('/media/'))
    const before = media()
    const next = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 9, 9])
    const preview = { png: solidPng(4, 4, [9, 9, 9]), cx: 1000000, cy: 1000000 }
    expect(setOleObjectData(reopened, slide, el, next, preview)).toBe(true)
    expect(setOleObjectData(reopened, slide, el, next)).toBe(false)
    expect(media()).toEqual(before)
    const again = await openPptx(await savePptx(reopened))
    const kept = again.deck.slides[0]!
    expect(readOlePackage(again, kept, kept.elements.at(-1)!)).toEqual({ bytes: next, ext: 'bin' })
    expect(patchedXml(kept.elements.at(-1)!)).toBe(patchedXml(el))
    expect(r.elementId).toBeTruthy()
  })

  it('a write-back redraws the object on a duplicated slide too, since both hold the one file', async () => {
    const opened = await openPptx(await createBlankPptx())
    addOleObject(opened, 0, {
      bytes: FILE,
      ext: 'docx',
      icon: solidPng(8, 4, [10, 20, 30]),
      offset: { x: 0, y: 0, cx: 1000000, cy: 500000 },
      content: { cx: 1000000, cy: 500000 },
    })
    duplicateSlide(opened, 0)
    const copy = opened.deck.slides[1]!
    const preview = { png: solidPng(4, 4, [9, 9, 9]), cx: 1000000, cy: 1000000 }
    expect(
      setOleObjectData(
        opened,
        copy,
        copy.elements.at(-1)!,
        new Uint8Array([80, 75, 3, 4, 2]),
        preview,
      ),
    ).toBe(true)
    const saved = await savePptx(opened)
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])
    const reopened = await openPptx(saved)
    const pictures = reopened.deck.slides.map((s) => {
      const el = s.elements.at(-1) as PassthroughElement
      return [el.transform?.offset.cy, el.previewPicture?.mediaRef]
    })
    expect(pictures[0]).toEqual(pictures[1])
    expect(pictures[0]![0]).toBe(1000000)
    expect([...reopened.archive.entries.keys()].filter((p) => p.includes('/media/'))).toHaveLength(
      1,
    )
  })
})

describe('an object stored as mc:Choice and mc:Fallback', () => {
  const edited = new Uint8Array([0x50, 0x4b, 3, 4, 7])
  const preview = { png: solidPng(6, 9, [1, 2, 3]), cx: 3000000, cy: 4000000 }
  const partOf = (opened: Awaited<ReturnType<typeof openPptx>>, path: string) =>
    new Uint8Array(opened.archive.entries.get(path)!)

  it('takes the edited file and the new picture in both branches and keeps the wrapper', async () => {
    const opened = await openPptx(await foreignForm(await contentObjectDeck()))
    const slide = () => opened.deck.slides[0]!
    const before = patchedXml(slide().elements.at(-1)!)
    const rId = /<p:oleObj [^>]*r:id="([^"]+)"/.exec(before)![1]
    expect(oleShowsContent(slide().elements.at(-1)!)).toBe(true)
    expect(setOleObjectData(opened, slide(), slide().elements.at(-1)!, edited, preview)).toBe(true)

    const saved = await savePptx(opened)
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])
    const reopened = await openPptx(saved)
    const el = reopened.deck.slides[0]!.elements.at(-1) as PassthroughElement
    const xml = patchedXml(el)
    const tags = xml.match(/<p:oleObj [^>]*>/g)!
    expect(tags).toHaveLength(2)
    for (const tag of tags) {
      expect(tag).toContain(`r:id="${rId}"`)
      expect(tag).toContain('imgW="3000000" imgH="4000000" progId="Word.Document.12"')
    }
    expect(xml).toContain(`<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice `)
    expect(xml).toMatch(/<mc:Choice [^>]*Requires="v"><p:oleObj [^>]*><p:embed\/><\/p:oleObj>/)
    expect(xml.match(/<a:ext cx="1500000" cy="2000000"\/>/g)).toHaveLength(2)
    // only the sizes and the picture's relationship differ
    const blank = (text: string) =>
      text
        .replace(/img[WH]="\d+"/g, '')
        .replace(/<a:ext cx="\d+" cy="\d+"\/>/g, '')
        .replace(/r:embed="[^"]+"/, '')
    expect(blank(xml)).toBe(blank(before))
    expect(partOf(reopened, el.previewPicture!.mediaRef!)).toEqual(new Uint8Array(preview.png))
    expect(readOlePackage(reopened, reopened.deck.slides[0]!, el)?.bytes).toEqual(edited)
    expect([...reopened.archive.entries.keys()].filter((p) => p.includes('/media/'))).toHaveLength(
      1,
    )
  })

  it('redraws the VML picture of the Choice along with the Fallback picture', async () => {
    const opened = await openPptx(await foreignForm(await contentObjectDeck(), {}))
    const slide = () => opened.deck.slides[0]!
    const vmlBefore = opened.archive.readText(VML_PATH)
    expect(setOleObjectData(opened, slide(), slide().elements.at(-1)!, edited, preview)).toBe(true)

    const reopened = await openPptx(await savePptx(opened))
    const el = reopened.deck.slides[0]!.elements.at(-1) as PassthroughElement
    expect(patchedXml(el)).toContain(`<p:oleObj spid="${SPID}" `)
    // the shape and its relationship id stand; the relationship leads to the new picture
    expect(reopened.archive.readText(VML_PATH)).toBe(vmlBefore)
    const vmlRel = reopened.archive.readRels(VML_PATH).get('rId1')!
    expect(reopened.archive.readRels(VML_PATH).size).toBe(1)
    expect(vmlRel.target).toBe(`../media/${el.previewPicture!.mediaRef!.split('/').pop()}`)
    expect(partOf(reopened, el.previewPicture!.mediaRef!)).toEqual(new Uint8Array(preview.png))
    expect([...reopened.archive.entries.keys()].filter((p) => p.includes('/media/'))).toHaveLength(
      1,
    )
  })

  it('leaves another shape that draws from the same VML picture as it was', async () => {
    const other = VML_SHAPE('_x0000_s1027', 'rId1')
    const both = (xml: string) => xml.replace(/o:relid="(rId\d+)"/, 'r:id="$1" o:relid="$1"')
    const deck = await JSZip.loadAsync(
      await foreignForm(await contentObjectDeck(), { shapes: other }),
    )
    deck.file(VML_PATH, both(await deck.file(VML_PATH)!.async('string')))
    const opened = await openPptx(await deck.generateAsync({ type: 'uint8array' }))
    const slide = () => opened.deck.slides[0]!
    expect(setOleObjectData(opened, slide(), slide().elements.at(-1)!, edited, preview)).toBe(true)
    const vml = opened.archive.readText(VML_PATH)!
    expect(vml).toContain(other)
    // the shape's picture is named twice over, and both names follow
    expect(vml).toContain(both(VML_SHAPE(SPID, 'rId2')))
    const rels = opened.archive.readRels(VML_PATH)
    expect(rels.get('rId1')!.target).toBe('../media/legacy1.png')
    expect(opened.archive.entries.has('ppt/media/legacy1.png')).toBe(true)
    expect(partOf(opened, `ppt/media/${rels.get('rId2')!.target.split('/').pop()}`)).toEqual(
      new Uint8Array(preview.png),
    )
  })

  it('redraws an object whose only picture is the VML one, and the copy on a duplicated slide once', async () => {
    const deck = await JSZip.loadAsync(await foreignForm(await contentObjectDeck(), {}))
    const path = 'ppt/slides/slide1.xml'
    const xml = await deck.file(path)!.async('string')
    deck.file(path, xml.replace(/<p:pic>[\s\S]*?<\/p:pic>/, ''))
    const opened = await openPptx(await deck.generateAsync({ type: 'uint8array' }))
    duplicateSlide(opened, 0)
    const first = opened.deck.slides[0]!
    expect(setOleObjectData(opened, first, first.elements.at(-1)!, edited, preview)).toBe(true)
    const reopened = await openPptx(await savePptx(opened))
    for (const s of reopened.deck.slides) {
      const el = s.elements.at(-1) as PassthroughElement
      expect(el.transform?.offset).toMatchObject({ cx: 1500000, cy: 2000000 })
      expect(partOf(reopened, el.previewPicture!.mediaRef!)).toEqual(new Uint8Array(preview.png))
    }
    expect(reopened.archive.readRels(VML_PATH).size).toBe(1)
    expect(reopened.archive.entries.has('ppt/media/legacy1.png')).toBe(false)
  })

  it('an icon in this form keeps its picture and its XML when its file is written back', async () => {
    const made = await openPptx(await createBlankPptx())
    const icon = solidPng(8, 8, [200, 200, 200])
    addOleObject(made, 0, { bytes: FILE, ext: 'xlsx', icon, offset: OFF })
    const opened = await openPptx(await foreignForm(await savePptx(made), {}))
    const slide = opened.deck.slides[0]!
    const el = slide.elements.at(-1)!
    const before = patchedXml(el)
    const entries = new Map(opened.archive.entries)
    expect(setOleObjectData(opened, slide, el, edited, preview)).toBe(true)
    expect(patchedXml(slide.elements.at(-1)!)).toBe(before)
    const changed = [...opened.archive.entries].filter(([p, b]) => entries.get(p) !== b)
    expect(changed.map(([p]) => p)).toEqual(['ppt/embeddings/Microsoft_Excel_Worksheet.xlsx'])
  })
})
