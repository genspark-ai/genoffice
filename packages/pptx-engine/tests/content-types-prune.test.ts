import { describe, it, expect } from 'vitest'
import { mkdtempSync, readFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import PptxGenJS from 'pptxgenjs'
import { openPptx, savePptx, saveTemplateToFile } from '../src/index'

async function buildZipBytes(parts: Record<string, string | Uint8Array>): Promise<Uint8Array> {
  const zip = new JSZip()
  for (const [name, content] of Object.entries(parts)) {
    zip.file(name, content)
  }
  return await zip.generateAsync({ type: 'uint8array' })
}

const MIN_MASTER_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
  '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>' +
  '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
  '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>'

const MIN_LAYOUT_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
  '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld></p:sldLayout>'

const MIN_SLIDE_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
  '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld></p:sld>'

const MIN_PRES_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
  '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
  '<p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>' +
  '<p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="12192000"/></p:presentation>'

const MIN_PRES_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>' +
  '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>' +
  '</Relationships>'

describe('pruneDanglingContentTypeOverrides on save', () => {
  it('prunes dangling slideMaster overrides from multi-slide pptxgenjs decks', async () => {
    const pptx = new PptxGenJS()
    pptx.addSlide().addText('Slide 1', { x: 1, y: 1, w: 4, h: 1 })
    pptx.addSlide().addText('Slide 2', { x: 1, y: 1, w: 4, h: 1 })
    pptx.addSlide().addText('Slide 3', { x: 1, y: 1, w: 4, h: 1 })

    const rawBytes = new Uint8Array((await pptx.write({ outputType: 'nodebuffer' })) as Buffer)
    const rawZip = await JSZip.loadAsync(rawBytes)
    const rawCt = await rawZip.file('[Content_Types].xml')!.async('string')
    expect(rawCt).toContain('/ppt/slideMasters/slideMaster2.xml')
    expect(rawCt).toContain('/ppt/slideMasters/slideMaster3.xml')

    const opened = await openPptx(rawBytes)
    const savedBytes = await savePptx(opened)
    const savedZip = await JSZip.loadAsync(savedBytes)
    const savedCt = await savedZip.file('[Content_Types].xml')!.async('string')

    expect(savedCt).toContain('/ppt/slideMasters/slideMaster1.xml')
    expect(savedCt).toContain('/ppt/slides/slide1.xml')
    expect(savedCt).toContain('/ppt/slides/slide2.xml')
    expect(savedCt).toContain('/ppt/slides/slide3.xml')
    expect(savedCt).not.toContain('/ppt/slideMasters/slideMaster2.xml')
    expect(savedCt).not.toContain('/ppt/slideMasters/slideMaster3.xml')
  })

  it('prunes them from a template copy too', async () => {
    const pptx = new PptxGenJS()
    pptx.addSlide().addText('Slide 1', { x: 1, y: 1, w: 4, h: 1 })
    pptx.addSlide().addText('Slide 2', { x: 1, y: 1, w: 4, h: 1 })
    const opened = await openPptx(
      new Uint8Array((await pptx.write({ outputType: 'nodebuffer' })) as Buffer),
    )
    const target = join(mkdtempSync(join(tmpdir(), 'ct-prune-potx-')), 'out.potx')
    await saveTemplateToFile(opened, target, Uint8Array.from([0xff, 0xd8, 0xff, 0xd9]))

    const zip = await JSZip.loadAsync(readFileSync(target))
    const ct = await zip.file('[Content_Types].xml')!.async('string')
    expect(ct).toContain('presentationml.template.main+xml')
    expect(ct).toContain('/ppt/slideMasters/slideMaster1.xml')
    expect(ct).not.toContain('/ppt/slideMasters/slideMaster2.xml')
  })

  it('deduplicates repeated overrides and keeps valid percent-encoded or case-differing parts', async () => {
    const ctXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>' +
      '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>' +
      '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      '<Override PartName="/ppt/slides/SLIDE1.XML" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      '<Override PartName="/ppt/media/my%20note.xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/media/q&amp;a.xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/slideMasters/slideMaster2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>' +
      '</Types>'

    const bytes = await buildZipBytes({
      '[Content_Types].xml': ctXml,
      '_rels/.rels':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>' +
        '</Relationships>',
      'ppt/presentation.xml': MIN_PRES_XML,
      'ppt/_rels/presentation.xml.rels': MIN_PRES_RELS,
      'ppt/slideMasters/slideMaster1.xml': MIN_MASTER_XML,
      'ppt/slideMasters/_rels/slideMaster1.xml.rels':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' +
        '</Relationships>',
      'ppt/slideLayouts/slideLayout1.xml': MIN_LAYOUT_XML,
      'ppt/slideLayouts/_rels/slideLayout1.xml.rels':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>' +
        '</Relationships>',
      'ppt/slides/slide1.xml': MIN_SLIDE_XML,
      'ppt/slides/_rels/slide1.xml.rels':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' +
        '</Relationships>',
      'ppt/media/my note.xml': '<note/>',
      'ppt/media/q&a.xml': '<note/>',
    })

    const opened = await openPptx(bytes)
    const savedBytes = await savePptx(opened)
    const savedZip = await JSZip.loadAsync(savedBytes)
    const savedCt = await savedZip.file('[Content_Types].xml')!.async('string')

    expect(savedCt).toContain('/ppt/slides/slide1.xml')
    expect(savedCt).not.toContain('/ppt/slides/SLIDE1.XML')
    expect(savedCt).toContain('/ppt/media/my%20note.xml')
    expect(savedCt).toContain('/ppt/media/q&amp;a.xml')
    expect(savedCt).not.toContain('/ppt/slideMasters/slideMaster2.xml')
  })

  it('keeps clean [Content_Types].xml byte-identical on round-trip save', async () => {
    const ctXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>' +
      '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>' +
      '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      '</Types>'

    const bytes = await buildZipBytes({
      '[Content_Types].xml': ctXml,
      '_rels/.rels':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>' +
        '</Relationships>',
      'ppt/presentation.xml': MIN_PRES_XML,
      'ppt/_rels/presentation.xml.rels': MIN_PRES_RELS,
      'ppt/slideMasters/slideMaster1.xml': MIN_MASTER_XML,
      'ppt/slideMasters/_rels/slideMaster1.xml.rels':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' +
        '</Relationships>',
      'ppt/slideLayouts/slideLayout1.xml': MIN_LAYOUT_XML,
      'ppt/slideLayouts/_rels/slideLayout1.xml.rels':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>' +
        '</Relationships>',
      'ppt/slides/slide1.xml': MIN_SLIDE_XML,
      'ppt/slides/_rels/slide1.xml.rels':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' +
        '</Relationships>',
    })

    const opened = await openPptx(bytes)
    const savedBytes = await savePptx(opened)
    const savedZip = await JSZip.loadAsync(savedBytes)
    const savedCt = await savedZip.file('[Content_Types].xml')!.async('string')
    expect(savedCt).toBe(ctXml)
  })
})
