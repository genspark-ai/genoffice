/**
 * Paragraphs mixing real text with inline pictures (cover pages, icon bullets)
 * must stay editable text paragraphs with run-level images — the image-block
 * classification used to drop every text run in the paragraph.
 */
import { describe, expect, it } from 'vitest'
import { generateParagraphXml, parseDocx, saveDocx, type GenerateContext } from '../src/index'
import { buildDocx, IMAGE_PARAGRAPH_XML } from './helpers/build-docx'
import { lonePictureOf } from './helpers/lone-picture'

const INLINE_IMAGE_RUN =
  '<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>' +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill></pic:pic>' +
  '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'

const ANCHORED_IMAGE_RUN = INLINE_IMAGE_RUN.replace(/wp:inline/g, 'wp:anchor')

describe('text + inline image mixed paragraphs', () => {
  it('keeps the text runs and carries the picture as an image run', async () => {
    const bodyXml =
      `<w:p><w:r><w:t>COVER TITLE</w:t></w:r>${INLINE_IMAGE_RUN}` +
      '<w:r><w:t>Group 1</w:t></w:r></w:p>'
    const doc = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
    const block = doc.blocks[0]
    expect(block.type).toBe('paragraph')
    const runs = block.runs!
    expect(runs.map((r) => r.text).join('')).toBe('COVER TITLEGroup 1')
    const imageRun = runs.find((r) => r.image)
    expect(imageRun?.image?.dataUrl).toMatch(/^data:image\/png;base64,/)
    expect(imageRun?.image?.widthPx).toBe(96)
  })

  it('a leading page-break run on a picture-only paragraph stays the break ahead of the picture', async () => {
    const bodyXml = `<w:p><w:r><w:br w:type="page"/></w:r>${INLINE_IMAGE_RUN}</w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
    expect(doc.blocks[0].type).toBe('paragraph')
    expect(doc.blocks[0].runs!.map((r) => r.text)).toEqual(['\f', ''])
    expect(lonePictureOf(doc.blocks[0])?.widthPx).toBe(96)
  })

  it('preserves a single-quoted leading page break ahead of a picture through save', async () => {
    const bodyXml = `<w:p><w:r><w:br w:type='page'/></w:r>${INLINE_IMAGE_RUN}</w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
    const block = doc.blocks[0]
    expect(block.runs!.map((r) => r.text)).toEqual(['\f', ''])
    expect(lonePictureOf(block)).toBeDefined()

    const saved = await saveDocx(doc, [{ kind: 'original', docxIndex: block.docxIndex! }])
    const reopened = await parseDocx(saved)
    expect(reopened.blocks[0].runs!.map((r) => r.text)).toEqual(['\f', ''])
    expect(lonePictureOf(reopened.blocks[0])).toBeDefined()
  })

  it('matches breaks with extra attributes or another attribute order', async () => {
    const bodyXml = `<w:p><w:r><w:br w:clear="none" w:type="page"/></w:r>${INLINE_IMAGE_RUN}</w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
    expect(doc.blocks[0].runs!.map((r) => r.text)).toEqual(['\f', ''])
    expect(lonePictureOf(doc.blocks[0])).toBeDefined()
  })

  it('a page-break run after the picture stays after it', async () => {
    const bodyXml = `<w:p>${INLINE_IMAGE_RUN}<w:r><w:br w:type="page"/></w:r></w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
    expect(doc.blocks[0].type).toBe('paragraph')
    expect(doc.blocks[0].runs!.map((r) => r.text)).toEqual(['', '\f'])
    expect(doc.blocks[0].format?.pageBreakBefore).toBeUndefined()
  })

  it('a picture alone in its line is the one run of its paragraph', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: IMAGE_PARAGRAPH_XML, withImage: true }))
    expect(doc.blocks[0].type).toBe('paragraph')
    expect(doc.blocks[0].runs).toHaveLength(1)
    expect(doc.blocks[0].runs![0].image?.dataUrl).toMatch(/^data:image\/png;base64,/)
  })

  it('a lone picture no run of the paragraph carries is not dropped', async () => {
    // runs wrapped at paragraph level are not read as runs: the picture stays a picture block
    const wrapped =
      '<w:p><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
      `<mc:Choice Requires="wps">${INLINE_IMAGE_RUN}</mc:Choice>` +
      '<mc:Fallback><w:r><w:t></w:t></w:r></mc:Fallback></mc:AlternateContent></w:p>'
    const doc = await parseDocx(await buildDocx({ bodyXml: wrapped, withImage: true }))
    expect(doc.blocks[0].type).toBe('image')
    expect(doc.blocks[0].imageDataUrl).toMatch(/^data:image\/png;base64,/)
    // a VML picture whose part is missing keeps its placeholder instead of an empty line
    const vml = (rId: string) =>
      '<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:96pt;height:48pt">' +
      `<v:imagedata r:id="${rId}"/></v:shape></w:pict></w:r></w:p>`
    const read = await parseDocx(
      await buildDocx({ bodyXml: vml('rId10') + vml('rId404'), withImage: true }),
    )
    expect(lonePictureOf(read.blocks[0])).toMatchObject({ widthPx: 128, heightPx: 64 })
    expect(read.blocks[1].type).toBe('passthrough')
  })

  it('an anchored picture sharing the paragraph with text keeps the text', async () => {
    const bodyXml = `<w:p>${ANCHORED_IMAGE_RUN}<w:r><w:t>Lorem ipsum body text</w:t></w:r></w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
    const block = doc.blocks[0]
    expect(block.type).toBe('paragraph')
    expect(block.runs!.map((r) => r.text).join('')).toBe('Lorem ipsum body text')
    const imageRun = block.runs!.find((r) => r.image)
    expect(imageRun?.image?.dataUrl).toMatch(/^data:image\/png;base64,/)
    // no wrap element on the anchor = in front of text
    expect(imageRun?.image?.wrap).toBe('front')
  })

  it('carries the anchor posOffset on the run image', async () => {
    const anchored = ANCHORED_IMAGE_RUN.replace(
      '<wp:extent',
      '<wp:positionH relativeFrom="column"><wp:posOffset>1882747</wp:posOffset></wp:positionH>' +
        '<wp:positionV relativeFrom="paragraph"><wp:posOffset>-104609</wp:posOffset></wp:positionV>' +
        '<wp:extent',
    )
    const bodyXml = `<w:p>${anchored}<w:r><w:t>wrapped text</w:t></w:r></w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
    const imageRun = doc.blocks[0].runs!.find((r) => r.image)
    expect(imageRun?.image?.offsetXEmu).toBe(1882747)
    expect(imageRun?.image?.offsetYEmu).toBe(-104609)
  })

  it('an anchored picture without text is still an image block', async () => {
    const bodyXml = `<w:p>${ANCHORED_IMAGE_RUN}</w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
    expect(doc.blocks[0].type).toBe('image')
    expect(doc.blocks[0].imageDataUrl).toMatch(/^data:image\/png;base64,/)
  })
})

describe('one run carrying several inline drawings', () => {
  const GEN_CTX: GenerateContext = {
    headingStyleIds: new Map(),
    allocateHyperlinkRel: () => 'rId999',
  }

  const inlineDrawing = (cx: number, cy: number): string =>
    `<w:drawing><wp:inline><wp:extent cx="${cx}" cy="${cy}"/>` +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic><pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill></pic:pic>' +
    '</a:graphicData></a:graphic></wp:inline></w:drawing>'

  it('splits the run so every drawing survives as its own image run', async () => {
    const bodyXml = `<w:p><w:r><w:rPr></w:rPr>${inlineDrawing(914400, 914400)}${inlineDrawing(457200, 457200)}</w:r></w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
    const block = doc.blocks[0]
    expect(block.type).toBe('paragraph')
    const imageRuns = block.runs!.filter((r) => r.image)
    expect(imageRuns).toHaveLength(2)
    expect(imageRuns.map((r) => r.image?.widthPx)).toEqual([96, 48])
    // an edit-triggered rebuild must write both pictures back
    const regen = generateParagraphXml({ type: 'paragraph', runs: block.runs! }, GEN_CTX)
    expect(regen.match(/<w:drawing>/g)).toHaveLength(2)
    expect(regen.match(/r:embed="rId10"/g)).toHaveLength(2)
  })

  it('keeps text between the drawings in document order', async () => {
    const bodyXml =
      `<w:p><w:r>${inlineDrawing(914400, 914400)}` +
      `<w:t>mid</w:t>${inlineDrawing(457200, 457200)}</w:r></w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
    const runs = doc.blocks[0].runs!
    expect(runs.filter((r) => r.image)).toHaveLength(2)
    expect(runs.map((r) => r.text).join('')).toBe('mid')
    const regen = generateParagraphXml({ type: 'paragraph', runs }, GEN_CTX)
    expect(regen.indexOf('mid')).toBeGreaterThan(regen.indexOf('<w:drawing>'))
    expect(regen.indexOf('mid')).toBeLessThan(regen.lastIndexOf('<w:drawing>'))
  })
})

describe('rotated run pictures', () => {
  const ROTATED_CELL_PIC =
    '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr>' +
    '<w:r><w:drawing><wp:inline><wp:extent cx="1905000" cy="952500"/>' +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic><pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill>' +
    '<pic:spPr><a:xfrm rot="5400000" flipH="1"><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
    '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:tc></w:tr></w:tbl>'

  it('keeps the pic xfrm rotation and flips on a table-cell run image', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: ROTATED_CELL_PIC, withImage: true }))
    const cell = doc.blocks.find((b) => b.type === 'table')!.table!.rows[0][0]
    const image = cell.richParas![0].runs[0].image!
    expect(image.widthPx).toBe(200)
    expect(image.heightPx).toBe(100)
    expect(image.rotDeg).toBe(90)
    expect(image.flipH).toBe(true)
    expect(image.flipV).toBeUndefined()
  })
})

describe('picture-only paragraph with a trailing page break', () => {
  it('keeps the break as the run after the picture', async () => {
    const bodyXml = `<w:p>${INLINE_IMAGE_RUN}<w:r><w:br w:type="page"/></w:r></w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
    expect(doc.blocks[0].type).toBe('paragraph')
    expect(doc.blocks[0].format?.pageBreakBefore).toBeUndefined()
    expect(doc.blocks[0].runs!.map((r) => (r.image ? 'picture' : r.text))).toEqual([
      'picture',
      '\f',
    ])
  })
})
