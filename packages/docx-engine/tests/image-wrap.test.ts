import { describe, expect, it } from 'vitest'
import {
  applyImageWrap,
  applyImageZOrder,
  anchorFramesOf,
  buildShapeParagraphXml,
  parseDocx,
  patchImageParagraphXml,
  saveDocx,
  setAnchorWrapDistances,
  swapAnchorWrap,
} from '../src/index'
import { buildDocx, IMAGE_PARAGRAPH_XML } from './helpers/build-docx'
import { lonePictureOf } from './helpers/lone-picture'

const ANCHOR_SQUARE_RIGHT_XML =
  '<w:p><w:r><w:drawing>' +
  '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:align>right</wp:align></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="914400" cy="914400"/>' +
  '<wp:wrapSquare wrapText="bothSides"/>' +
  '<wp:docPr id="1" name="图片 1"/>' +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill></pic:pic>' +
  '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>'

describe('image text wrap (wp:anchor)', () => {
  it('changes the wrap of one drawing and leaves the others of its paragraph alone', () => {
    const run = /<w:r>.*<\/w:r>/.exec(ANCHOR_SQUARE_RIGHT_XML)![0]
    const inline = applyImageWrap(run, null)
    for (const [before, after] of [
      ['', run],
      [inline, ''],
      [inline, run],
    ]) {
      const xml = `<w:p>${before}${run}${after}</w:p>`
      const moved = applyImageWrap(xml, 'topBottom', { x: 100, y: 200 })
      expect(moved).toBe(
        `<w:p>${before}${applyImageWrap(run, 'topBottom', { x: 100, y: 200 })}${after}</w:p>`,
      )
      expect(swapAnchorWrap(xml, 'front')).toBe(
        `<w:p>${before}${swapAnchorWrap(run, 'front')}${after}</w:p>`,
      )
    }
  })

  it('leaves the wrap of a drawing inside its text alone', () => {
    const inner = ANCHOR_SQUARE_RIGHT_XML
    const outer = inner.replace('<pic:pic>', `<wps:txbx>${inner}</wps:txbx><pic:pic>`)
    for (const out of [applyImageWrap(outer, 'topBottom'), swapAnchorWrap(outer, 'topBottom')]) {
      expect(out).toContain(`<wps:txbx>${inner}</wps:txbx>`)
      expect(out.match(/<wp:wrapTopAndBottom\/>/g)).toHaveLength(1)
    }
  })

  it('parses wrap mode from anchored images', async () => {
    const bytes = await buildDocx({ bodyXml: ANCHOR_SQUARE_RIGHT_XML, withImage: true })
    const doc = await parseDocx(bytes)
    expect(doc.blocks[0].type).toBe('image')
    expect(doc.blocks[0].imageWrap).toBe('square-right')
  })

  it('parses behind / topAndBottom / front variants', async () => {
    // behind = behindDoc with NO wrap element; an explicit wrap element wins
    // (Word draws behindDoc+wrapSquare behind the text and still wraps around it)
    const behind = ANCHOR_SQUARE_RIGHT_XML.replace('behindDoc="0"', 'behindDoc="1"').replace(
      '<wp:wrapSquare wrapText="bothSides"/>',
      '<wp:wrapNone/>',
    )
    const behindWithWrap = ANCHOR_SQUARE_RIGHT_XML.replace('behindDoc="0"', 'behindDoc="1"')
    expect(
      (await parseDocx(await buildDocx({ bodyXml: behindWithWrap, withImage: true }))).blocks[0]
        .imageWrap,
    ).toBe('square-right')
    const topBottom = ANCHOR_SQUARE_RIGHT_XML.replace(
      '<wp:wrapSquare wrapText="bothSides"/>',
      '<wp:wrapTopAndBottom/>',
    )
    const front = ANCHOR_SQUARE_RIGHT_XML.replace(
      '<wp:wrapSquare wrapText="bothSides"/>',
      '<wp:wrapNone/>',
    )
    for (const [xml, expected] of [
      [behind, 'behind'],
      [topBottom, 'topBottom'],
      [front, 'front'],
    ] as const) {
      const doc = await parseDocx(await buildDocx({ bodyXml: xml, withImage: true }))
      expect(doc.blocks[0].imageWrap).toBe(expected)
    }
    const inline = await parseDocx(
      await buildDocx({ bodyXml: IMAGE_PARAGRAPH_XML, withImage: true }),
    )
    expect(lonePictureOf(inline.blocks[0])).toBeDefined()
    expect(lonePictureOf(inline.blocks[0])!.wrap).toBeUndefined()
  })

  it('parses the picture outline (pic:spPr a:ln solid fill, tdf#162551)', async () => {
    const withLn = ANCHOR_SQUARE_RIGHT_XML.replace(
      '<pic:pic><pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill></pic:pic>',
      '<pic:pic><pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill>' +
        '<pic:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="FFD428"/></a:solidFill></a:ln></pic:spPr></pic:pic>',
    )
    const doc = await parseDocx(await buildDocx({ bodyXml: withLn, withImage: true }))
    expect(doc.blocks[0].imageBorder).toEqual({ color: 'FFD428', widthPt: 2.25 })
    const noFill = withLn.replace(
      '<a:solidFill><a:srgbClr val="FFD428"/></a:solidFill>',
      '<a:noFill/>',
    )
    expect(
      (await parseDocx(await buildDocx({ bodyXml: noFill, withImage: true }))).blocks[0]
        .imageBorder,
    ).toBeUndefined()
  })

  it('derives the float side from wrapText and far posOffset (tdf#97090)', async () => {
    const withPosH = (posH: string, wrapText = 'bothSides') =>
      ANCHOR_SQUARE_RIGHT_XML.replace(
        '<wp:positionH relativeFrom="column"><wp:align>right</wp:align></wp:positionH>',
        posH,
      ).replace('wrapText="bothSides"', `wrapText="${wrapText}"`)
    const cases: Array<[string, string, string]> = [
      // text on the left only -> object floats right
      [
        '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>',
        'left',
        'square-right',
      ],
      // text on the right only -> object floats left even with a far offset
      [
        '<wp:positionH relativeFrom="column"><wp:posOffset>5000000</wp:posOffset></wp:positionH>',
        'right',
        'square-left',
      ],
      // bothSides + absolute X past mid-body -> right
      [
        '<wp:positionH relativeFrom="column"><wp:posOffset>3187064</wp:posOffset></wp:positionH>',
        'bothSides',
        'square-right',
      ],
      // bothSides + near X -> left
      [
        '<wp:positionH relativeFrom="column"><wp:posOffset>100000</wp:posOffset></wp:positionH>',
        'bothSides',
        'square-left',
      ],
    ]
    for (const [posH, wrapText, expected] of cases) {
      const doc = await parseDocx(
        await buildDocx({ bodyXml: withPosH(posH, wrapText), withImage: true }),
      )
      expect(doc.blocks[0].imageWrap, `${wrapText} ${posH}`).toBe(expected)
    }
  })

  it('floats a wide bothSides picture right when its center passes mid-body (public issue #118)', async () => {
    // left edge before the midline, but the 3in-wide body fills the right half
    const xml = ANCHOR_SQUARE_RIGHT_XML.replace(
      '<wp:positionH relativeFrom="column"><wp:align>right</wp:align></wp:positionH>',
      '<wp:positionH relativeFrom="column"><wp:posOffset>2407073</wp:posOffset></wp:positionH>',
    ).replace('<wp:extent cx="914400" cy="914400"/>', '<wp:extent cx="2851200" cy="2138400"/>')
    const doc = await parseDocx(await buildDocx({ bodyXml: xml, withImage: true }))
    expect(doc.blocks[0].imageWrap).toBe('square-right')
    expect(doc.blocks[0].imageOffsetXEmu).toBe(2407073)
    expect(doc.blocks[0].imageWrapDistTopEmu).toBe(0)
    expect(doc.blocks[0].imageWrapDistBottomEmu).toBe(0)
    expect(doc.blocks[0].imageWrapDistLeftEmu).toBe(114300)
    expect(doc.blocks[0].imageWrapDistRightEmu).toBe(114300)
  })

  it('keeps leading spaces and first-line indent before a picture alone in its line (public issue #118)', async () => {
    const xml = IMAGE_PARAGRAPH_XML.replace(
      '<w:p>',
      '<w:p><w:pPr><w:ind w:firstLine="420"/>' +
        '<w:rPr><w:rFonts w:eastAsia="SimSun"/><w:sz w:val="24"/></w:rPr></w:pPr>' +
        '<w:r><w:t xml:space="preserve">    </w:t></w:r>',
    )
    const doc = await parseDocx(await buildDocx({ bodyXml: xml, withImage: true }))
    const block = doc.blocks[0]
    // the spaces are a run of the paragraph, sized like any text of it
    expect(block.runs!.map((run) => run.text)).toEqual(['    ', ''])
    expect(block.runs![0].sizeHalfPoints).toBeUndefined()
    expect(block.format?.indentFirstLine).toBe(420)
    expect(lonePictureOf(block)).toMatchObject({ widthPx: 96, lineFontEastAsia: 'SimSun' })

    const explicit = xml.replace(
      '<w:r><w:t xml:space="preserve">    </w:t></w:r>',
      '<w:r><w:rPr><w:sz w:val="24"/></w:rPr>' + '<w:t xml:space="preserve">    </w:t></w:r>',
    )
    const explicitBlock = (await parseDocx(await buildDocx({ bodyXml: explicit, withImage: true })))
      .blocks[0]
    expect(explicitBlock.runs![0]).toMatchObject({ text: '    ', sizeHalfPoints: 24 })
    expect(lonePictureOf(explicitBlock)?.widthPx).toBe(96)
  })

  it('keeps the picture paragraph line rule, mark rPr and a leading tab', async () => {
    const xml = IMAGE_PARAGRAPH_XML.replace(
      '<w:p>',
      '<w:p><w:pPr><w:spacing w:before="100" w:line="360" w:lineRule="auto"/>' +
        '<w:rPr><w:rFonts w:ascii="Verdana" w:hAnsi="Verdana" w:eastAsia="SimSun"/><w:sz w:val="20"/></w:rPr></w:pPr>' +
        '<w:r><w:tab/></w:r>',
    )
    const block = (await parseDocx(await buildDocx({ bodyXml: xml, withImage: true }))).blocks[0]
    expect(block.format?.lineRawTwips).toBe(360)
    expect(block.format?.lineRule).toBe('auto')
    expect(lonePictureOf(block)).toMatchObject({
      lineFont: 'Verdana',
      lineFontEastAsia: 'SimSun',
      lineSizeHalfPoints: 20,
    })
    expect(block.runs!.map((run) => run.text)).toEqual(['\t', ''])
    const paired = xml.replace('<w:tab/>', '<w:tab></w:tab>')
    const pairedBlock = (await parseDocx(await buildDocx({ bodyXml: paired, withImage: true })))
      .blocks[0]
    expect(pairedBlock.runs!.map((run) => run.text)).toEqual(['\t', ''])
    expect(lonePictureOf(pairedBlock)).toBeDefined()

    const exact = xml.replace('w:line="360" w:lineRule="auto"', 'w:line="300" w:lineRule="exact"')
    const exactBlock = (await parseDocx(await buildDocx({ bodyXml: exact, withImage: true })))
      .blocks[0]
    expect(exactBlock.format?.lineRule).toBe('exact')
    expect(lonePictureOf(exactBlock)).toBeDefined()
    const plain = (
      await parseDocx(await buildDocx({ bodyXml: IMAGE_PARAGRAPH_XML, withImage: true }))
    ).blocks[0]
    expect(plain.format?.lineRawTwips).toBeUndefined()
    expect(lonePictureOf(plain)).toBeDefined()
    expect(lonePictureOf(plain)!.lineFont).toBeUndefined()
  })

  it('the picture line font follows the drawing run and its style, not the paragraph mark', async () => {
    const style =
      '<w:style w:type="paragraph" w:styleId="NoSpacing"><w:name w:val="No Spacing"/>' +
      '<w:rPr><w:rFonts w:ascii="Book Antiqua" w:hAnsi="Book Antiqua" w:eastAsia="Times New Roman"/><w:sz w:val="20"/></w:rPr></w:style>'
    const xml = IMAGE_PARAGRAPH_XML.replace(
      '<w:p><w:r>',
      '<w:p><w:pPr><w:pStyle w:val="NoSpacing"/><w:spacing w:line="480" w:lineRule="auto"/>' +
        '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="24"/></w:rPr></w:pPr>' +
        '<w:r><w:rPr><w:noProof/></w:rPr>',
    )
    const styled = (
      await parseDocx(await buildDocx({ bodyXml: xml, withImage: true, extraStylesXml: style }))
    ).blocks[0]
    expect(lonePictureOf(styled)).toMatchObject({
      lineFont: 'Book Antiqua',
      lineFontEastAsia: 'Times New Roman',
      lineSizeHalfPoints: 20,
    })

    const direct = xml.replace(
      '<w:r><w:rPr><w:noProof/></w:rPr>',
      '<w:r><w:rPr><w:rFonts w:ascii="Verdana" w:hAnsi="Verdana"/><w:sz w:val="36"/></w:rPr>',
    )
    const directBlock = (
      await parseDocx(await buildDocx({ bodyXml: direct, withImage: true, extraStylesXml: style }))
    ).blocks[0]
    expect(lonePictureOf(directBlock)).toMatchObject({
      lineFont: 'Verdana',
      lineSizeHalfPoints: 36,
    })
  })

  it('converts inline -> square anchor with position and wrap elements', () => {
    const out = applyImageWrap(IMAGE_PARAGRAPH_XML, 'square-left')
    expect(out).toContain('<wp:anchor')
    expect(out).not.toContain('<wp:inline')
    expect(out).toContain('behindDoc="0"')
    expect(out).toContain('<wp:align>left</wp:align>')
    expect(out).toContain('<wp:wrapSquare wrapText="bothSides"/>')
    // schema order: positionH before extent, wrap after extent and before the graphic
    expect(out.indexOf('<wp:positionH')).toBeLessThan(out.indexOf('<wp:extent'))
    expect(out.indexOf('<wp:wrapSquare')).toBeGreaterThan(out.indexOf('<wp:extent'))
    expect(out.indexOf('<wp:wrapSquare')).toBeLessThan(out.indexOf('<a:graphic'))
  })

  it('converts anchor -> inline', () => {
    const out = applyImageWrap(ANCHOR_SQUARE_RIGHT_XML, null)
    expect(out).toContain('<wp:inline')
    expect(out).not.toContain('<wp:anchor')
    expect(out).not.toContain('wp:positionH')
    expect(out).not.toContain('wp:wrapSquare')
    expect(out).toContain('<wp:extent cx="914400"')
  })

  it('changes wrap on an existing anchor', () => {
    const out = applyImageWrap(ANCHOR_SQUARE_RIGHT_XML, 'behind')
    expect(out).toContain('behindDoc="1"')
    expect(out).toContain('<wp:wrapNone/>')
    expect(out).not.toContain('wp:wrapSquare')
  })

  it('zOrder raises relativeHeight so stacked behind anchors keep paint order', () => {
    const out = applyImageWrap(ANCHOR_SQUARE_RIGHT_XML, 'behind', undefined, undefined, 7)
    expect(out).toContain('relativeHeight="251658247"')
    // default stays at the base value
    const plain = applyImageWrap(ANCHOR_SQUARE_RIGHT_XML, 'behind')
    expect(plain).toContain('relativeHeight="251658240"')
  })

  it('applies margin-relative position presets (Word position gallery)', () => {
    const out = applyImageWrap(IMAGE_PARAGRAPH_XML, 'square-right', undefined, {
      h: 'center',
      v: 'bottom',
    })
    expect(out).toContain(
      '<wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH>',
    )
    expect(out).toContain(
      '<wp:positionV relativeFrom="margin"><wp:align>bottom</wp:align></wp:positionV>',
    )
    // centred, the picture is on the side its wrap names
    expect(out).toContain('<wp:wrapSquare wrapText="left"/>')
  })

  it('round-trips a position preset through saveDocx + reparse', async () => {
    const bytes = await buildDocx({ bodyXml: IMAGE_PARAGRAPH_XML, withImage: true })
    const parsed = await parseDocx(bytes)
    const saved = await saveDocx(parsed, [
      {
        kind: 'xml',
        xml: applyImageWrap(parsed.blocks[0].originalXml!, 'square-left', undefined, {
          h: 'left',
          v: 'top',
        }),
      },
    ])
    const p2 = await parseDocx(saved)
    expect(p2.blocks[0].imageWrap).toBe('square-left')
    expect(p2.blocks[0].imagePosH).toBe('left')
    expect(p2.blocks[0].imagePosV).toBe('top')
    // numeric posOffset must not leak in from the align-based position
    expect(p2.blocks[0].imageOffsetXEmu).toBeUndefined()
  })

  it('round-trips wrap changes through saveDocx', async () => {
    const bytes = await buildDocx({ bodyXml: IMAGE_PARAGRAPH_XML, withImage: true })
    const parsed = await parseDocx(bytes)
    const floated = await saveDocx(parsed, [
      { kind: 'xml', xml: applyImageWrap(parsed.blocks[0].originalXml!, 'square-right') },
    ])
    const p2 = await parseDocx(floated)
    expect(p2.blocks[0].imageWrap).toBe('square-right')
    const backInline = await saveDocx(p2, [
      { kind: 'xml', xml: applyImageWrap(p2.blocks[0].originalXml!, null) },
    ])
    const p3 = await parseDocx(backInline)
    expect(p3.blocks[0].type).toBe('paragraph')
    expect(lonePictureOf(p3.blocks[0])!.wrap).toBeUndefined()
    expect(lonePictureOf(p3.blocks[0])!.dataUrl).toBeTruthy()
  })

  it('parses imageZOrder from a non-base relativeHeight (round-trip paint order)', async () => {
    // relativeHeight = 251658240 base + 5
    const xml = ANCHOR_SQUARE_RIGHT_XML.replace('relativeHeight="1"', 'relativeHeight="251658245"')
    const doc = await parseDocx(await buildDocx({ bodyXml: xml, withImage: true }))
    expect(doc.blocks[0].imageZOrder).toBe(5)

    // base value (or absent) leaves imageZOrder undefined
    const base = ANCHOR_SQUARE_RIGHT_XML.replace('relativeHeight="1"', 'relativeHeight="251658240"')
    const doc2 = await parseDocx(await buildDocx({ bodyXml: base, withImage: true }))
    expect(doc2.blocks[0].imageZOrder).toBeUndefined()
  })

  it('applyImageZOrder re-encodes relativeHeight and nothing else', () => {
    const out = applyImageZOrder(ANCHOR_SQUARE_RIGHT_XML, 3)
    expect(out).toContain('relativeHeight="251658243"')
    // byte-identical apart from the one attribute value: position basis,
    // wrap element and distances must survive a pure reorder
    expect(out.replace('relativeHeight="251658243"', 'relativeHeight="1"')).toBe(
      ANCHOR_SQUARE_RIGHT_XML,
    )
    // no rank = base level; inline (no anchor) passes through untouched
    expect(applyImageZOrder(ANCHOR_SQUARE_RIGHT_XML)).toContain('relativeHeight="251658240"')
    expect(applyImageZOrder(IMAGE_PARAGRAPH_XML, 5)).toBe(IMAGE_PARAGRAPH_XML)
  })

  it('compresses wild producer relativeHeight values to compact ranks', async () => {
    // LibreOffice-style: arbitrary small relativeHeight (1, 7) decodes to huge
    // negative ranks; parse re-ranks the document's anchors 0..n-1 in paint
    // order so the editor's ±1 reorder steps and CSS bands stay meaningful
    const second = ANCHOR_SQUARE_RIGHT_XML.replace(
      'relativeHeight="1"',
      'relativeHeight="7"',
    ).replace('id="1" name="图片 1"', 'id="2" name="图片 2"')
    const doc = await parseDocx(
      await buildDocx({ bodyXml: ANCHOR_SQUARE_RIGHT_XML + second, withImage: true }),
    )
    expect(doc.blocks[0].imageZOrder).toBeUndefined() // rank 0 = base level
    expect(doc.blocks[1].imageZOrder).toBe(1)
  })

  it('round-trips imageZOrder through applyImageWrap + saveDocx + reparse', async () => {
    const bytes = await buildDocx({ bodyXml: IMAGE_PARAGRAPH_XML, withImage: true })
    const parsed = await parseDocx(bytes)
    // float it in front with a stacking rank of 3
    const saved = await saveDocx(parsed, [
      {
        kind: 'xml',
        xml: applyImageWrap(parsed.blocks[0].originalXml!, 'front', undefined, undefined, 3),
      },
    ])
    const p2 = await parseDocx(saved)
    expect(p2.blocks[0].imageWrap).toBe('front')
    expect(p2.blocks[0].imageZOrder).toBe(3)
    // bump the rank; wrap unchanged
    const bumped = await saveDocx(p2, [
      {
        kind: 'xml',
        xml: applyImageWrap(p2.blocks[0].originalXml!, 'front', undefined, undefined, 13),
      },
    ])
    const p3 = await parseDocx(bumped)
    expect(p3.blocks[0].imageZOrder).toBe(13)
  })

  it('embeds new images as anchors when NewImage.wrap is set', async () => {
    const bytes = await buildDocx({ bodyXml: '<w:p><w:r><w:t>x</w:t></w:r></w:p>' })
    const parsed = await parseDocx(bytes)
    const saved = await saveDocx(parsed, [
      { kind: 'original', docxIndex: 0 },
      {
        kind: 'image',
        image: {
          base64:
            'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
          mime: 'image/png',
          widthPx: 100,
          heightPx: 80,
          wrap: 'square-left',
        },
      },
    ])
    const p2 = await parseDocx(saved)
    const img = p2.blocks.find((b) => b.type === 'image')!
    expect(img.imageWrap).toBe('square-left')
    expect(img.imageWidthPx).toBe(100)
  })
})

const WRAP_TIGHT_POLYGON =
  '<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0">' +
  '<wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/>' +
  '<wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapTight>'

describe('tight / through wrap (wrapPolygon fidelity)', () => {
  const tightXml = ANCHOR_SQUARE_RIGHT_XML.replace(
    '<wp:wrapSquare wrapText="bothSides"/>',
    WRAP_TIGHT_POLYGON,
  )
  const throughXml = ANCHOR_SQUARE_RIGHT_XML.replace(
    '<wp:wrapSquare wrapText="bothSides"/>',
    '<wp:wrapThrough wrapText="bothSides"><wp:wrapPolygon><wp:start x="1" y="2"/></wp:wrapPolygon></wp:wrapThrough>',
  )

  it('parses tight / through as their own modes (no square downgrade)', async () => {
    const tight = await parseDocx(await buildDocx({ bodyXml: tightXml, withImage: true }))
    expect(tight.blocks[0].imageWrap).toBe('tight-right')
    const through = await parseDocx(await buildDocx({ bodyXml: throughXml, withImage: true }))
    expect(through.blocks[0].imageWrap).toBe('through-right')
  })

  it('re-applying the same tight wrap keeps the original wrapPolygon bytes', () => {
    const out = applyImageWrap(tightXml, 'tight-right')
    expect(out).toContain(WRAP_TIGHT_POLYGON)
    expect(out).not.toContain('wp:wrapSquare')
  })

  it('free-position drag (posOffset) on a tight image keeps the polygon', () => {
    const out = applyImageWrap(tightXml, 'tight-right', { x: 12345, y: 67890 })
    expect(out).toContain('<wp:posOffset>12345</wp:posOffset>')
    // left of the midline, the wrap says the text is on the left of a picture on the right
    expect(out).toContain(WRAP_TIGHT_POLYGON.replace('bothSides', 'left'))
  })

  it('explicitly switching a tight image to square rebuilds as wrapSquare', () => {
    const out = applyImageWrap(tightXml, 'square-left')
    expect(out).toContain('<wp:wrapSquare wrapText="bothSides"/>')
    expect(out).not.toContain('wp:wrapTight')
  })

  it('a square picture switched to tight or through gets the outline of its rectangle', async () => {
    for (const [wrap, element] of [
      ['tight-right', 'wp:wrapTight'],
      ['through-right', 'wp:wrapThrough'],
    ] as const) {
      const rebuilt = applyImageWrap(ANCHOR_SQUARE_RIGHT_XML, wrap)
      const swapped = swapAnchorWrap(ANCHOR_SQUARE_RIGHT_XML, wrap)
      for (const out of [rebuilt, swapped]) {
        expect(out).not.toContain('wp:wrapSquare')
        expect(out).toContain(
          `<${element} wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/>` +
            '<wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/>' +
            `<wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></${element}>` +
            '<wp:docPr',
        )
      }
      // the swap leaves the anchor and its position alone
      expect(swapped).toContain('<wp:positionH relativeFrom="column"><wp:align>right</wp:align>')
      expect(swapped).toContain('relativeHeight="1"')
      const doc = await parseDocx(await buildDocx({ bodyXml: swapped, withImage: true }))
      expect(doc.blocks[0].imageWrap).toBe(wrap)
    }
  })

  it('tight and through hand the same outline to each other', () => {
    const outline =
      '<wp:wrapPolygon edited="1"><wp:start x="300" y="0"/><wp:lineTo x="0" y="9000"/>' +
      '<wp:lineTo x="21000" y="21600"/><wp:lineTo x="300" y="0"/></wp:wrapPolygon>'
    const tight = ANCHOR_SQUARE_RIGHT_XML.replace(
      '<wp:wrapSquare wrapText="bothSides"/>',
      `<wp:wrapTight wrapText="left">${outline}</wp:wrapTight>`,
    )
    // a rebuild places the picture afresh, so the side comes from the place again
    for (const [through, text] of [
      [swapAnchorWrap(tight, 'through-right'), 'left'],
      [applyImageWrap(tight, 'through-right'), 'bothSides'],
    ]) {
      expect(through).toContain(`<wp:wrapThrough wrapText="${text}">${outline}</wp:wrapThrough>`)
      expect(through).not.toContain('wp:wrapTight')
      expect(swapAnchorWrap(through, 'tight-right')).toContain(
        `<wp:wrapTight wrapText="${text}">${outline}</wp:wrapTight>`,
      )
    }
  })

  it('an in-line picture made tight is anchored with a polygon', () => {
    const out = applyImageWrap(IMAGE_PARAGRAPH_XML, 'tight-left')
    expect(out).toContain('<wp:anchor ')
    expect(out).toMatch(/<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0">/)
  })

  it('a tight wrap without a polygon is not kept as it is', () => {
    const bare = ANCHOR_SQUARE_RIGHT_XML.replace(
      '<wp:wrapSquare wrapText="bothSides"/>',
      '<wp:wrapTight wrapText="bothSides"/>',
    )
    expect(applyImageWrap(bare, 'tight-right')).toContain('<wp:wrapPolygon edited="0">')
  })

  it('keeps an inline photo gallery flowing next to banded anchors', async () => {
    const anchored = (offYEmu: number) =>
      '<w:r><w:drawing>' +
      '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
      '<wp:simplePos x="0" y="0"/>' +
      '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
      `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${offYEmu}</wp:posOffset></wp:positionV>` +
      '<wp:extent cx="1905000" cy="952500"/>' +
      '<wp:wrapTopAndBottom/>' +
      '<wp:docPr id="1" name="p"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic><pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill></pic:pic>' +
      '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
    const inlinePic =
      '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
      '<wp:extent cx="1905000" cy="2520000"/><wp:docPr id="2" name="g"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic><pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill></pic:pic>' +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
    const body =
      '<w:p>' +
      anchored(0) +
      anchored(3810000) +
      '<w:r><w:t>7</w:t></w:r>' +
      inlinePic.repeat(8) +
      '</w:p>'
    const doc = await parseDocx(await buildDocx({ bodyXml: body, withImage: true }))
    const block = doc.blocks[0]
    // a protected textbox block cannot be split across pages: a gallery taller
    // than one page would be clipped to the anchor paragraph's first page
    expect(block.type).not.toBe('passthrough')
    expect((block.runs ?? []).filter((r) => r.image)).toHaveLength(10)
  })

  it('displaces an allowOverlap="0" anchor colliding with a sibling (tdf#134114)', async () => {
    const anchorPic = (attrs: string, cx: number, cy: number) =>
      '<w:r><w:drawing>' +
      `<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" ${attrs}>` +
      '<wp:simplePos x="0" y="0"/>' +
      '<wp:positionH relativeFrom="column"><wp:align>center</wp:align></wp:positionH>' +
      '<wp:positionV relativeFrom="paragraph"><wp:posOffset>180340</wp:posOffset></wp:positionV>' +
      `<wp:extent cx="${cx}" cy="${cy}"/>` +
      '<wp:wrapSquare wrapText="bothSides"/>' +
      '<wp:docPr id="1" name="p"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic><pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill></pic:pic>' +
      '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
    const body =
      '<w:p>' +
      anchorPic('allowOverlap="1"', 802800, 1198800) +
      anchorPic('allowOverlap="0"', 1432800, 1076400) +
      '<w:r><w:t>No overlap in the frames, please.</w:t></w:r></w:p>'
    const doc = await parseDocx(await buildDocx({ bodyXml: body, withImage: true }))
    const imgs = (doc.blocks[0].runs ?? []).filter((r) => r.image)
    expect(imgs).toHaveLength(2)
    // positionH align=center + wrapSquare maps to the centered topBottom slot
    expect(imgs[0].image!.wrap).toBe('topBottom')
    // the colliding allowOverlap="0" picture leaves the flow as a front overlay
    // under the collider's box
    expect(imgs[1].image!.wrap).toBe('front')
    expect(imgs[1].image!.offsetYEmu).toBe(Math.round((125.86 + 2) * 9525))
  })

  it('tight wrap round-trips through save + reparse', async () => {
    const bytes = await buildDocx({ bodyXml: tightXml, withImage: true })
    const parsed = await parseDocx(bytes)
    const saved = await saveDocx(parsed, [
      {
        kind: 'xml',
        xml: applyImageWrap(parsed.blocks[0].originalXml!, 'tight-right', { x: 100, y: 200 }),
      },
    ])
    const p2 = await parseDocx(saved)
    expect(p2.blocks[0].imageWrap).toBe('tight-right')
    expect(p2.blocks[0].imageOffsetXEmu).toBe(100)
    expect(p2.blocks[0].originalXml).toContain('<wp:wrapPolygon')
  })
})

describe('picture paragraph layout metadata', () => {
  it('reads a w:br w:clear break beside a side-wrapped picture into its anchor line', async () => {
    const xml = ANCHOR_SQUARE_RIGHT_XML.replace(
      '</w:r></w:p>',
      '</w:r><w:r><w:br w:type="textWrapping" w:clear="all"/></w:r></w:p>',
    )
    const doc = await parseDocx(await buildDocx({ bodyXml: xml, withImage: true }))
    expect(doc.blocks[0].type).toBe('image')
    expect(doc.blocks[0].anchorLine?.clear).toBe('all')
    const plain = await parseDocx(
      await buildDocx({ bodyXml: ANCHOR_SQUARE_RIGHT_XML, withImage: true }),
    )
    expect(plain.blocks[0].anchorLine?.clear).toBeUndefined()
  })

  it('keeps the direct spacing of an inline picture paragraph', async () => {
    const xml = IMAGE_PARAGRAPH_XML.replace(
      '<w:p>',
      '<w:p><w:pPr><w:spacing w:before="200" w:after="280"/></w:pPr>',
    )
    const doc = await parseDocx(await buildDocx({ bodyXml: xml, withImage: true }))
    expect(lonePictureOf(doc.blocks[0])).toBeDefined()
    expect(doc.blocks[0].format?.spaceBefore).toBe(200)
    expect(doc.blocks[0].format?.spaceAfter).toBe(280)
    // no direct spacing: the paragraph takes the docDefaults after-spacing the fixture declares (160)
    const bare = await parseDocx(await buildDocx({ bodyXml: IMAGE_PARAGRAPH_XML, withImage: true }))
    expect(bare.blocks[0].format?.spaceAfter).toBeUndefined()
    expect(bare.blocks[0].format?.effective?.spacing.after).toBe(bare.docDefaults?.spaceAfterTwips)
    expect(bare.blocks[0].format?.effective?.spacing.after).toBe(160)
  })

  it('resolves an inline picture paragraph spacing through its style chain', async () => {
    const extraStylesXml =
      '<w:style w:type="paragraph" w:styleId="FigBase"><w:name w:val="Fig Base"/>' +
      '<w:pPr><w:spacing w:before="240" w:after="240"/></w:pPr></w:style>' +
      '<w:style w:type="paragraph" w:styleId="Fig"><w:name w:val="Fig"/>' +
      '<w:basedOn w:val="FigBase"/><w:pPr><w:spacing w:after="60"/></w:pPr></w:style>'
    const xml = IMAGE_PARAGRAPH_XML.replace('<w:p>', '<w:p><w:pPr><w:pStyle w:val="Fig"/></w:pPr>')
    const doc = await parseDocx(await buildDocx({ bodyXml: xml, withImage: true, extraStylesXml }))
    expect(lonePictureOf(doc.blocks[0])).toBeDefined()
    expect(doc.blocks[0].styleId).toBe('Fig')
    expect(doc.blocks[0].format?.effective?.spacing).toMatchObject({ before: 240, after: 60 })
    const direct = xml.replace('</w:pPr>', '<w:spacing w:before="0"/></w:pPr>')
    const d2 = await parseDocx(
      await buildDocx({ bodyXml: direct, withImage: true, extraStylesXml }),
    )
    expect(d2.blocks[0].format?.spaceBefore).toBe(0)
    expect(d2.blocks[0].format?.effective?.spacing.before).toBe(0)
  })

  it('keeps the inline picture effectExtent as extra line room', async () => {
    const xml = IMAGE_PARAGRAPH_XML.replace(
      '<wp:extent cx="914400" cy="914400"/>',
      '<wp:extent cx="914400" cy="914400"/><wp:effectExtent l="0" t="19050" r="0" b="6350"/>',
    )
    const doc = await parseDocx(await buildDocx({ bodyXml: xml, withImage: true }))
    expect(lonePictureOf(doc.blocks[0])).toMatchObject({ effectTopPx: 2, effectBottomPx: 0.67 })
    const bare = await parseDocx(await buildDocx({ bodyXml: IMAGE_PARAGRAPH_XML, withImage: true }))
    expect(lonePictureOf(bare.blocks[0])).toBeDefined()
    expect(lonePictureOf(bare.blocks[0])!.effectBottomPx).toBeUndefined()
  })
  it('writes each axis of a position in the frame it is given', () => {
    const pos = (out: string, axis: 'H' | 'V') =>
      new RegExp(`<wp:position${axis} relativeFrom="(\\w+)"><wp:posOffset>(-?\\d+)</wp:posOffset>`)
        .exec(out)
        ?.slice(1)
    // the column and the paragraph unless told otherwise
    const plain = applyImageWrap(ANCHOR_SQUARE_RIGHT_XML, 'front', { x: 100, y: 200 })
    expect([pos(plain, 'H'), pos(plain, 'V')]).toEqual([
      ['column', '100'],
      ['paragraph', '200'],
    ])
    // a shape drawn at page offsets is written against the page
    const page = applyImageWrap(ANCHOR_SQUARE_RIGHT_XML, 'front', {
      x: 100,
      y: 200,
      relH: 'page',
      relV: 'page',
    })
    expect([pos(page, 'H'), pos(page, 'V')]).toEqual([
      ['page', '100'],
      ['page', '200'],
    ])
    // the two axes can differ
    const mixed = applyImageWrap(ANCHOR_SQUARE_RIGHT_XML, 'front', {
      x: 100,
      y: 200,
      relH: 'column',
      relV: 'margin',
    })
    expect([pos(mixed, 'H'), pos(mixed, 'V')]).toEqual([
      ['column', '100'],
      ['margin', '200'],
    ])
  })
})

describe('distance from text and position frames of an anchor', () => {
  it('writes the sides that are given and differ, leaving the rest of the tag', async () => {
    const out = setAnchorWrapDistances(ANCHOR_SQUARE_RIGHT_XML, {
      topEmu: 91440,
      bottomEmu: 0,
      leftEmu: 228600,
    })
    expect(out).toContain(
      '<wp:anchor distT="91440" distB="0" distL="228600" distR="114300" simplePos="0" relativeHeight="1"',
    )
    const doc = await parseDocx(await buildDocx({ bodyXml: out, withImage: true }))
    expect(doc.blocks[0]).toMatchObject({
      imageWrapDistTopEmu: 91440,
      imageWrapDistBottomEmu: 0,
      imageWrapDistLeftEmu: 228600,
      imageWrapDistRightEmu: 114300,
    })
  })

  it('keeps the bytes when every side is already at its value', () => {
    const spaced = ANCHOR_SQUARE_RIGHT_XML.replace('distT="0"', "distT = '0'")
    expect(setAnchorWrapDistances(spaced, { topEmu: 0, leftEmu: 114300, rightEmu: null })).toBe(
      spaced,
    )
    expect(setAnchorWrapDistances(IMAGE_PARAGRAPH_XML, { topEmu: 5 })).toBe(IMAGE_PARAGRAPH_XML)
  })

  it('adds a side the anchor does not name and rounds a negative one up to none', () => {
    const bare = ANCHOR_SQUARE_RIGHT_XML.replace(' distT="0"', '')
    expect(setAnchorWrapDistances(bare, { topEmu: 12700.4, bottomEmu: -5 })).toContain(
      '<wp:anchor distT="12700" distB="0" distL="114300"',
    )
  })

  it('restates an offset in another frame', async () => {
    const placed = ANCHOR_SQUARE_RIGHT_XML.replace(
      '<wp:align>right</wp:align>',
      '<wp:posOffset>100</wp:posOffset>',
    )
    const out = patchImageParagraphXml(placed, {
      posOffsetX: 914500,
      posOffsetY: 457200,
      relH: 'page',
      relV: 'margin',
    })
    expect(out).toContain(
      '<wp:positionH relativeFrom="page"><wp:posOffset>914500</wp:posOffset></wp:positionH>',
    )
    expect(out).toContain(
      '<wp:positionV relativeFrom="margin"><wp:posOffset>457200</wp:posOffset></wp:positionV>',
    )
    const doc = await parseDocx(await buildDocx({ bodyXml: out, withImage: true }))
    expect(doc.blocks[0]).toMatchObject({
      imageRelH: 'page',
      imageRelV: 'margin',
      imageOffsetXEmu: 914500,
      imageOffsetYEmu: 457200,
    })
  })

  it('restates a frame the file spells with single quotes or spaces', () => {
    const placed = ANCHOR_SQUARE_RIGHT_XML.replace(
      '<wp:align>right</wp:align>',
      '<wp:posOffset>100</wp:posOffset>',
    )
      .replace(/<wp:positionH relativeFrom="[^"]*"/, "<wp:positionH relativeFrom = 'column'")
      .replace(/<wp:positionV relativeFrom="[^"]*"/, "<wp:positionV relativeFrom='paragraph'")
    const out = patchImageParagraphXml(placed, {
      posOffsetX: 914500,
      posOffsetY: 457200,
      relH: 'page',
      relV: 'margin',
    })
    expect(out).toContain(
      '<wp:positionH relativeFrom = "page"><wp:posOffset>914500</wp:posOffset></wp:positionH>',
    )
    expect(out).toContain(
      '<wp:positionV relativeFrom="margin"><wp:posOffset>457200</wp:posOffset></wp:positionV>',
    )
  })

  it('leaves the frame of an axis placed by alignment', () => {
    const out = patchImageParagraphXml(ANCHOR_SQUARE_RIGHT_XML, { relH: 'page' })
    expect(out).toBe(ANCHOR_SQUARE_RIGHT_XML)
  })
})

describe('what a wrap change leaves of the anchor', () => {
  const placed = (x: number, wrap = '<wp:wrapSquare wrapText="bothSides"/>') =>
    ANCHOR_SQUARE_RIGHT_XML.replace(
      '<wp:align>right</wp:align>',
      `<wp:posOffset>${x}</wp:posOffset>`,
    ).replace('<wp:wrapSquare wrapText="bothSides"/>', wrap)
  const sideOf = async (xml: string) =>
    (await parseDocx(await buildDocx({ bodyXml: xml, withImage: true }))).blocks[0].imageWrap

  it('names the frames as the file spells them', () => {
    expect(anchorFramesOf(ANCHOR_SQUARE_RIGHT_XML)).toEqual({ h: 'column', v: 'paragraph' })
    expect(
      anchorFramesOf(
        ANCHOR_SQUARE_RIGHT_XML.replace('"column"', '"character"').replace('"paragraph"', "'line'"),
      ),
    ).toEqual({ h: 'character', v: 'line' })
    expect(anchorFramesOf(IMAGE_PARAGRAPH_XML)).toEqual({})
  })

  it('a picture placed by an offset reads back on the side it was given, where it stands', async () => {
    // at the left of the body: its place reads as left, so the right side has to be said
    const left = placed(100)
    expect(swapAnchorWrap(left, 'square-left')).toBe(left)
    const flipped = swapAnchorWrap(left, 'square-right')
    expect(flipped).toContain('<wp:wrapSquare wrapText="left"/>')
    expect(flipped).toContain('<wp:posOffset>100</wp:posOffset>')
    expect(await sideOf(flipped)).toBe('square-right')
    expect(await sideOf(swapAnchorWrap(flipped, 'square-left'))).toBe('square-left')
    // past the midline its place reads as right
    const right = placed(4000000)
    expect(swapAnchorWrap(right, 'square-right')).toBe(right)
    const back = swapAnchorWrap(right, 'square-left')
    expect(back).toContain('<wp:wrapSquare wrapText="right"/>')
    expect(await sideOf(back)).toBe('square-left')
  })

  it('a picture placed by an alignment takes the alignment of its side', async () => {
    const out = swapAnchorWrap(ANCHOR_SQUARE_RIGHT_XML, 'square-left')
    expect(out).toContain('<wp:positionH relativeFrom="column"><wp:align>left</wp:align>')
    expect(out).toContain('<wp:wrapSquare wrapText="bothSides"/>')
    expect(await sideOf(out)).toBe('square-left')
  })

  it('a swap within one kind keeps the element as the file wrote it', () => {
    const own = placed(
      100,
      '<wp:wrapSquare wrapText="largest" distT="12700"><wp:effectExtent l="1" t="2" r="3" b="4"/></wp:wrapSquare>',
    )
    expect(swapAnchorWrap(own, 'square-left')).toBe(own)
  })

  it('an anchor rebuilt for a new place keeps its distances, lock and overlap', () => {
    const own = ANCHOR_SQUARE_RIGHT_XML.replace(
      'distT="0" distB="0" distL="114300" distR="114300"',
      'distT="1" distB="2" distL="3" distR="4"',
    )
      .replace('locked="0"', 'locked="1"')
      .replace('layoutInCell="1"', 'layoutInCell="0"')
      .replace('allowOverlap="1"', 'allowOverlap="0"')
    const out = applyImageWrap(own, 'square-left', undefined, { h: 'center', v: 'top' }, 5)
    expect(out).toContain(
      '<wp:anchor distT="1" distB="2" distL="3" distR="4" simplePos="0" relativeHeight="251658245" behindDoc="0" locked="1" layoutInCell="0" allowOverlap="0">',
    )
    expect(out).toContain('<wp:positionH relativeFrom="margin"><wp:align>center</wp:align>')
  })

  it('keeps sibling drawings in one paragraph wrapped (genoffice#3565)', async () => {
    const second = ANCHOR_SQUARE_RIGHT_XML.replace('id="1" name="图片 1"', 'id="2" name="图片 2"')
      .replace('<wp:align>right</wp:align>', '<wp:align>left</wp:align>')
      .replace('relativeHeight="1"', 'relativeHeight="2"')
    const secondDrawing = second.replace(/^<w:p><w:r>/, '').replace(/<\/w:r><\/w:p>$/, '')
    // Two drawings in the same w:p, no text of its own
    const two = ANCHOR_SQUARE_RIGHT_XML.replace('</w:p>', `<w:r>${secondDrawing}</w:r></w:p>`)
    const moved = applyImageWrap(two, 'square-left', { x: 1000, y: 2000 })
    const anchors = moved.match(/<wp:anchor[\s\S]*?<\/wp:anchor>/g)!
    expect(anchors).toHaveLength(2)
    // both keep their own wrap element, the second one untouched
    expect(anchors[0]).toContain('<wp:wrapSquare')
    expect(anchors[0]).toContain('<wp:posOffset>1000</wp:posOffset>')
    expect(anchors[1]).toBe(second.match(/<wp:anchor[\s\S]*?<\/wp:anchor>/)![0])
    const parsed = await parseDocx(await buildDocx({ bodyXml: moved, withImage: true }))
    const out = await saveDocx(parsed, [{ kind: 'xml', xml: moved }])
    const JSZip = (await import('jszip')).default
    const zip = await JSZip.loadAsync(out)
    const docXml = await zip.file('word/document.xml')!.async('string')
    expect(docXml.match(/<wp:wrapSquare/g)).toHaveLength(2)
  })

  it.each([
    { shapeId: '99', drawingIndex: 0, boxIndex: 0 },
    { drawingIndex: 99, boxIndex: 0 },
    { boxIndex: 99 },
  ])('leaves every drawing untouched when the requested target is missing (%o)', (location) => {
    const box = buildShapeParagraphXml({ prst: 'rect', withTextbox: true, id: 2 })
    const two = ANCHOR_SQUARE_RIGHT_XML.replace(/<\/w:p>$/, box.slice('<w:p>'.length))
    expect(applyImageWrap(two, 'behind', { x: 1000, y: 2000 }, undefined, 3, location)).toBe(two)
  })

  it('edits the only drawing when an explicit location cannot name it', () => {
    const shape = buildShapeParagraphXml({ prst: 'rect', withTextbox: false, id: 7 })
    const moved = applyImageWrap(shape, 'behind', { x: 1000, y: 2000 }, undefined, 3, {
      boxIndex: 0,
    })
    expect(moved).not.toBe(shape)
    expect(moved).toContain('<wp:posOffset>1000</wp:posOffset>')
    expect(moved).toContain('<wp:posOffset>2000</wp:posOffset>')
    expect(moved).toContain('<wp:wrapNone/>')
    expect(moved).toContain('behindDoc="1"')
  })

  it('moves a textbox after an inline picture without converting the picture', () => {
    const box = buildShapeParagraphXml({ prst: 'rect', withTextbox: true, id: 2 })
    const before = IMAGE_PARAGRAPH_XML.replace(/<\/w:p>$/, '')
    const two = before + box.slice('<w:p>'.length)
    const moved = applyImageWrap(two, 'behind', { x: 1000, y: 2000 }, undefined, 3, {
      drawingIndex: 1,
      boxIndex: 0,
    })
    expect(moved.startsWith(before)).toBe(true)
    expect(moved).toContain('<wp:posOffset>1000</wp:posOffset>')
    expect(moved).toContain('<wp:wrapNone/>')
  })

  it('addresses a specific drawing by shapeId when a paragraph carries several', () => {
    const second = ANCHOR_SQUARE_RIGHT_XML.replace(
      'id="1" name="图片 1"',
      'id="2" name="图片 2"',
    ).replace('<pic:pic>', '<pic:pic><pic:cNvPr id="2" name="图片 2"/>')
    const secondDrawing = second.replace(/^<w:p><w:r>/, '').replace(/<\/w:r><\/w:p>$/, '')
    const two = ANCHOR_SQUARE_RIGHT_XML.replace('</w:p>', `<w:r>${secondDrawing}</w:r></w:p>`)
    const out = applyImageWrap(two, 'behind', undefined, undefined, 3, {
      shapeId: '2',
      boxIndex: 1,
    })
    const anchors = out.match(/<wp:anchor[\s\S]*?<\/wp:anchor>/g)!
    expect(anchors[0]).toBe(ANCHOR_SQUARE_RIGHT_XML.match(/<wp:anchor[\s\S]*?<\/wp:anchor>/)![0])
    expect(anchors[1]).toContain('behindDoc="1"')
    expect(anchors[1]).toContain('<wp:wrapNone/>')
    expect(anchors[1]).toContain('relativeHeight="251658243"')
  })
})
