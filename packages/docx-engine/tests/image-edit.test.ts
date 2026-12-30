import { describe, expect, it } from 'vitest'
import {
  applyImageWrap,
  parseDocx,
  patchImageParagraphXml,
  pictureCropOf,
  runPictureAltOf,
} from '../src/index'
import { buildDocx, IMAGE_PARAGRAPH_XML } from './helpers/build-docx'
import { lonePictureOf } from './helpers/lone-picture'

/** A minimal floating image paragraph with numeric posOffset */
const ANCHOR_IMAGE_XML =
  '<w:p><w:r><w:drawing>' +
  '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>914400</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>457200</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="914400" cy="914400"/>' +
  '<wp:wrapSquare wrapText="bothSides"/>' +
  '<wp:docPr id="1" name="图片 1"/>' +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill></pic:pic>' +
  '</a:graphicData></a:graphic>' +
  '</wp:anchor>' +
  '</w:drawing></w:r></w:p>'

describe('image metadata parsing', () => {
  it('exposes display size from wp:extent', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: IMAGE_PARAGRAPH_XML, withImage: true }))
    const img = lonePictureOf(doc.blocks[0])!
    // 914400 EMU = 96 px
    expect(img.widthPx).toBe(96)
    expect(img.heightPx).toBe(96)
    expect(doc.blocks[0].format?.align).toBeUndefined()
  })

  it('exposes centered alignment', async () => {
    const centered = IMAGE_PARAGRAPH_XML.replace(
      '<w:p>',
      '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>',
    )
    const doc = await parseDocx(await buildDocx({ bodyXml: centered, withImage: true }))
    expect(lonePictureOf(doc.blocks[0])).toBeDefined()
    expect(doc.blocks[0].format?.align).toBe('center')
  })
})

describe('alternative text', () => {
  const PICTURE = IMAGE_PARAGRAPH_XML.replace(
    '<a:graphic ',
    '<wp:docPr id="1" name="Picture 1"/><a:graphic ',
  )
  const described = PICTURE.replace('name="Picture 1"', 'name="Picture 1" descr="A &amp; B"')

  it('is read from the drawing', async () => {
    const plain = await parseDocx(await buildDocx({ bodyXml: PICTURE, withImage: true }))
    expect(runPictureAltOf(lonePictureOf(plain.blocks[0])!.xml)).toBe('')
    const doc = await parseDocx(await buildDocx({ bodyXml: described, withImage: true }))
    expect(runPictureAltOf(lonePictureOf(doc.blocks[0])!.xml)).toBe('A & B')
  })

  it('is written, replaced and removed on the drawing, and nowhere else', () => {
    const set = patchImageParagraphXml(PICTURE, { altText: 'a "red" <kite>' })
    expect(set).toMatch(/<wp:docPr\b[^>]* descr="a &quot;red&quot; &lt;kite&gt;"/)
    const again = patchImageParagraphXml(set, { altText: 'other' })
    expect(again.match(/descr=/g)).toHaveLength(1)
    expect(again).toMatch(/<wp:docPr\b[^>]* descr="other"/)
    expect(patchImageParagraphXml(again, { altText: '' })).toBe(PICTURE)
    expect(patchImageParagraphXml(described, { widthPx: 10, heightPx: 10 })).toContain(
      'descr="A &amp; B"',
    )
  })
})

describe('source crop of unchanged bytes', () => {
  const pic = (blipFill: string) =>
    `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><a:graphic><pic:pic><pic:blipFill>${blipFill}</pic:blipFill></pic:pic></a:graphic></wp:inline></w:drawing></w:r></w:p>`
  const SVG_BLIP =
    '<a:blip r:embed="rId10"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip r:embed="rId11"/></a:ext></a:extLst></a:blip>'

  it('is written after the blip, the blip and its SVG left as they are', () => {
    const out = patchImageParagraphXml(pic(`${SVG_BLIP}<a:stretch><a:fillRect/></a:stretch>`), {
      crop: { l: 0.25, t: 0.1, r: 0.125, b: 0 },
    })
    expect(out).toContain(
      `${SVG_BLIP}<a:srcRect l="25000" t="10000" r="12500"/><a:stretch><a:fillRect/></a:stretch>`,
    )
  })

  it('replaces the crop the file has, and a crop of nothing removes it', () => {
    const had = pic('<a:blip r:embed="rId10"/><a:srcRect l="5000" b="5000"/><a:stretch/>')
    const out = patchImageParagraphXml(had, { crop: { l: 0.5, t: 0, r: 0, b: 0.2 } })
    expect(out).toContain('<a:blip r:embed="rId10"/><a:srcRect l="50000" b="20000"/><a:stretch/>')
    expect(out.match(/<a:srcRect/g)).toHaveLength(1)
    expect(patchImageParagraphXml(had, { crop: { l: 0, t: 0, r: 0, b: 0 } })).toContain(
      '<a:blip r:embed="rId10"/><a:stretch/>',
    )
  })

  it('is read back as the crop of the picture', async () => {
    const xml = patchImageParagraphXml(IMAGE_PARAGRAPH_XML, {
      crop: { l: 0.25, t: 0.1, r: 0.125, b: 0.05 },
    })
    const doc = await parseDocx(await buildDocx({ bodyXml: xml, withImage: true }))
    expect(pictureCropOf(lonePictureOf(doc.blocks[0])!.xml)).toEqual({
      l: 0.25,
      t: 0.1,
      r: 0.125,
      b: 0.05,
    })
  })
})

describe('patchImageParagraphXml', () => {
  it('rewrites wp:extent and a:ext size', () => {
    const xml =
      '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>' +
      '<a:graphic><pic:pic><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm></pic:spPr></pic:pic></a:graphic>' +
      '</wp:inline></w:drawing></w:r></w:p>'
    const out = patchImageParagraphXml(xml, { widthPx: 192, heightPx: 96 })
    expect(out).toContain('<wp:extent cx="1828800" cy="914400"/>')
    expect(out).toContain('<a:ext cx="1828800" cy="914400"/>')
  })

  it('adds, replaces and removes w:jc', () => {
    const xml = '<w:p><w:r><w:t>x</w:t></w:r></w:p>'
    const centered = patchImageParagraphXml(xml, { align: 'center' })
    expect(centered).toContain('<w:pPr><w:jc w:val="center"/></w:pPr>')

    const right = patchImageParagraphXml(centered, { align: 'right' })
    expect(right).toContain('<w:jc w:val="right"/>')
    expect(right).not.toContain('w:val="center"')

    const cleared = patchImageParagraphXml(right, { align: null })
    expect(cleared).not.toContain('<w:jc')
  })

  it('inserts w:jc before the paragraph-mark rPr', () => {
    const xml = '<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>'
    const out = patchImageParagraphXml(xml, { align: 'center' })
    expect(out).toContain('<w:pPr><w:jc w:val="center"/><w:rPr><w:b/></w:rPr></w:pPr>')
  })

  it('round-trips size + align through the parser', async () => {
    const patched = patchImageParagraphXml(IMAGE_PARAGRAPH_XML, {
      widthPx: 200,
      heightPx: 150,
      align: 'center',
    })
    const doc = await parseDocx(await buildDocx({ bodyXml: patched, withImage: true }))
    expect(lonePictureOf(doc.blocks[0])).toMatchObject({ widthPx: 200, heightPx: 150 })
    expect(doc.blocks[0].format?.align).toBe('center')
  })

  it('replaces single-quoted image transform attributes', () => {
    const xml =
      '<w:p><w:r><w:drawing><wp:inline><a:graphic><pic:pic><pic:spPr>' +
      "<a:xfrm rot='0' flipH='0'></a:xfrm></pic:spPr></pic:pic></a:graphic></wp:inline></w:drawing></w:r></w:p>"
    const out = patchImageParagraphXml(xml, { rotDeg: 90, flipH: false })
    expect(out).toContain('<a:xfrm rot="5400000">')
    expect(out).not.toContain("rot='0'")
    expect(out).not.toContain('flipH')
  })

  it('ignores non-finite dimensions, rotation, and offsets instead of writing them verbatim', () => {
    const xml =
      '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>' +
      '<a:graphic><pic:pic><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm></pic:spPr></pic:pic></a:graphic>' +
      '</wp:inline></w:drawing></w:r></w:p>'
    expect(patchImageParagraphXml(xml, { widthPx: Infinity, heightPx: 96 })).toBe(xml)
    expect(patchImageParagraphXml(xml, { widthPx: 192, heightPx: Number.NaN })).toBe(xml)
    // Non-finite rotation is ignored (never written verbatim); the zero
    // effectExtent recompute is the same benign no-op as rotDeg: 0.
    for (const rotDeg of [Number.NaN, Infinity]) {
      const out = patchImageParagraphXml(xml, { rotDeg })
      expect(out).not.toContain('NaN')
      expect(out).not.toContain('Infinity')
      expect(out).not.toContain('rot=')
    }
    const anchored = patchImageParagraphXml(ANCHOR_IMAGE_XML, {
      posOffsetX: Number.NaN,
      posOffsetY: Infinity,
    })
    expect(anchored).not.toContain('NaN')
    expect(anchored).not.toContain('Infinity')
  })
})

describe('image posOffset (free-position drag)', () => {
  it('parses posOffset from anchor images', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: ANCHOR_IMAGE_XML, withImage: true }))
    const img = doc.blocks[0]
    expect(img.type).toBe('image')
    expect(img.imageOffsetXEmu).toBe(914400)
    expect(img.imageOffsetYEmu).toBe(457200)
    expect(img.imageWrap).toBe('square-left')
  })

  it('patchImageParagraphXml rewrites posOffset values', () => {
    const out = patchImageParagraphXml(ANCHOR_IMAGE_XML, {
      posOffsetX: 1828800,
      posOffsetY: 914400,
    })
    expect(out).toContain(
      '<wp:positionH relativeFrom="column"><wp:posOffset>1828800</wp:posOffset></wp:positionH>',
    )
    expect(out).toContain(
      '<wp:positionV relativeFrom="paragraph"><wp:posOffset>914400</wp:posOffset></wp:positionV>',
    )
    // Original structure untouched
    expect(out).toContain('relativeHeight="251658240"')
  })

  it('patchImageParagraphXml turns an alignment keyword into the dragged offset', () => {
    const aligned = ANCHOR_IMAGE_XML.replace(
      /(<wp:positionH[^>]*>)<wp:posOffset>-?\d+<\/wp:posOffset>/,
      '$1<wp:align>left</wp:align>',
    )
    expect(aligned).toContain('<wp:align>left</wp:align>')
    const out = patchImageParagraphXml(aligned, { posOffsetX: 1905000 })
    expect(out).toContain(
      '<wp:positionH relativeFrom="column"><wp:posOffset>1905000</wp:posOffset></wp:positionH>',
    )
    expect(out).not.toContain('<wp:align>')
  })

  it.each(['leftMargin', 'rightMargin'])(
    'a moved %s strip picture is saved against the margin its offset counts from',
    (strip) => {
      const xml = ANCHOR_IMAGE_XML.replace('relativeFrom="column"', `relativeFrom="${strip}"`)
      const out = patchImageParagraphXml(xml, { posOffsetX: -731520, posXFromMargin: true })
      expect(out).toContain(
        '<wp:positionH relativeFrom="margin"><wp:posOffset>-731520</wp:posOffset></wp:positionH>',
      )
      expect(patchImageParagraphXml(xml, { posOffsetY: 1, posXFromMargin: true })).toContain(
        `<wp:positionH relativeFrom="${strip}"><wp:posOffset>914400</wp:posOffset>`,
      )
      expect(
        patchImageParagraphXml(ANCHOR_IMAGE_XML, { posOffsetX: 5, posXFromMargin: true }),
      ).toContain('<wp:positionH relativeFrom="column"><wp:posOffset>5</wp:posOffset>')
    },
  )

  it('patchImageParagraphXml leaves images without posOffset unchanged', () => {
    // IMAGE_PARAGRAPH_XML is inline (no posOffset) — no rewrite should happen
    const unchanged = patchImageParagraphXml(IMAGE_PARAGRAPH_XML, {
      posOffsetX: 100000,
    })
    expect(unchanged).toBe(IMAGE_PARAGRAPH_XML)
  })

  it('applyImageWrap with posOffset uses numeric posOffset instead of align', () => {
    const out = applyImageWrap(IMAGE_PARAGRAPH_XML, 'square-left', { x: 914400, y: 457200 })
    expect(out).toContain(
      '<wp:positionH relativeFrom="column"><wp:posOffset>914400</wp:posOffset></wp:positionH>',
    )
    expect(out).toContain(
      '<wp:positionV relativeFrom="paragraph"><wp:posOffset>457200</wp:posOffset></wp:positionV>',
    )
    expect(out).not.toContain('<wp:align>')
  })

  it('applyImageWrap without posOffset uses named alignment', () => {
    const out = applyImageWrap(IMAGE_PARAGRAPH_XML, 'square-left')
    expect(out).toContain('<wp:align>left</wp:align>')
    // V position uses posOffset(0) when no numeric offset provided (existing behavior)
    expect(out).toContain(
      '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>',
    )
    // H position uses named align, not posOffset
    expect(out).not.toContain('<wp:positionH relativeFrom="column"><wp:posOffset>')
  })

  it('round-trips posOffset through the parser', async () => {
    // Apply wrap with posOffset, then parse back
    const wrapped = applyImageWrap(IMAGE_PARAGRAPH_XML, 'square-left', { x: 1828800, y: 914400 })
    const doc = await parseDocx(await buildDocx({ bodyXml: wrapped, withImage: true }))
    const img = doc.blocks[0]
    expect(img.imageWrap).toBe('square-left')
    expect(img.imageOffsetXEmu).toBe(1828800)
    expect(img.imageOffsetYEmu).toBe(914400)
  })
})
