import { describe, expect, it } from 'vitest'
import {
  patchTextboxHeights,
  patchTextboxParas,
  rawPprOfParagraph,
  patchTextboxSizes,
  textboxParaTexts,
  type TextboxParaPatch,
} from '../src/generate'
import { parseDocx } from '../src/parse'
import { saveDocx } from '../src/patch'
import { buildDocx } from './helpers/build-docx'
import { packageXmlProblems } from './helpers/strict-xml'

const TXBX_CONTENT =
  '<w:txbxContent>' +
  '<w:p><w:r><w:rPr><w:rFonts w:ascii="Courier New"/><w:color w:val="415461"/><w:sz w:val="22"/></w:rPr>' +
  '<w:t>**Current date:** {Month}</w:t></w:r></w:p>' +
  '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>CRITICAL</w:t></w:r></w:p>' +
  '</w:txbxContent>'

/** anchored DrawingML code box with the VML fallback twin Word always writes */
const TEXTBOX_PARAGRAPH =
  '<w:p><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  '<mc:Choice Requires="wps"><w:drawing>' +
  '<wp:anchor behindDoc="1" simplePos="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/><wp:extent cx="6038850" cy="1704975"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="6038850" cy="1704975"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  '<a:solidFill><a:srgbClr val="F5F5F5"/></a:solidFill>' +
  '<a:ln w="9524"><a:solidFill><a:srgbClr val="CCCCCC"/></a:solidFill></a:ln></wps:spPr>' +
  `<wps:txbx>${TXBX_CONTENT}</wps:txbx></wps:wsp>` +
  '</a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>' +
  '<mc:Fallback><w:pict>' +
  '<v:rect xmlns:v="urn:schemas-microsoft-com:vml" id="box1" style="position:absolute">' +
  `<v:textbox>${TXBX_CONTENT}</v:textbox></v:rect>` +
  '</w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>'

const para = (patch: TextboxParaPatch): TextboxParaPatch => patch

/** a picture inside the box, so the drawing carries a second, unrelated a:ext */
const PIC_IN_BOX =
  '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="457200" cy="457200"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
  '<pic:blipFill><a:blip r:embed="rId4"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'

/** a textbox whose shape carries no a:xfrm of its own (only wp:extent sizes it) */
const BOX_WITH_PICTURE = (spPr: string) =>
  '<w:p><w:r><w:drawing><wp:anchor><wp:extent cx="6038850" cy="1704975"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  spPr +
  `<wps:txbx><w:txbxContent><w:p><w:r><w:t>caption</w:t></w:r></w:p>${PIC_IN_BOX}</w:txbxContent></wps:txbx>` +
  '</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>'

const PIC_EXT = '<a:ext cx="457200" cy="457200"/>'

describe('textbox editing', () => {
  it('extracts the box size from the shape extent', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: TEXTBOX_PARAGRAPH }))
    const box = doc.blocks[0].textboxes?.[0]
    expect(box?.widthPx).toBe(634) // 6038850 EMU / 9525
    // no spAutoFit -> fixed height, Word clips overflow
    expect(box?.heightPx).toBe(179) // 1704975 EMU / 9525
  })

  it('skips the fixed height when the shape auto-fits its text', async () => {
    const autoFitXml = TEXTBOX_PARAGRAPH.replace(
      '<wps:txbx>',
      '<wps:bodyPr><a:spAutoFit/></wps:bodyPr><wps:txbx>',
    )
    const doc = await parseDocx(await buildDocx({ bodyXml: autoFitXml }))
    const box = doc.blocks[0].textboxes?.[0]
    expect(box?.widthPx).toBe(634)
    expect(box?.heightPx).toBeUndefined()
  })

  it('extracts text insets and paragraph geometry used by Word', async () => {
    const formatted = TEXTBOX_PARAGRAPH.replace(
      '<wps:txbx>',
      '<wps:bodyPr lIns="0" tIns="47625" rIns="95250" bIns="0"/><wps:txbx>',
    ).replace(
      '<w:p><w:r><w:rPr><w:rFonts',
      '<w:p><w:pPr><w:spacing w:line="312" w:lineRule="auto" w:before="211" w:after="40"/>' +
        '<w:ind w:left="180" w:right="90" w:firstLine="60"/></w:pPr><w:r><w:rPr><w:rFonts',
    )
    const doc = await parseDocx(await buildDocx({ bodyXml: formatted }))
    const box = doc.blocks[0].textboxes?.[0]

    expect(box).toMatchObject({
      insetLeftPx: 0,
      insetTopPx: 5,
      insetRightPx: 10,
      insetBottomPx: 0,
    })
    expect(box?.paras[0]).toMatchObject({
      lineSpacing: 1.3,
      spaceBefore: 211,
      spaceAfter: 40,
      indentLeft: 180,
      indentRight: 90,
      indentFirstLine: 60,
    })
  })

  it('extracts w:pStyle of textbox paragraphs so document style CSS reaches them', async () => {
    const styled = TEXTBOX_PARAGRAPH.replace(
      '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>',
      '<w:p><w:pPr><w:pStyle w:val="KeyPoint"/><w:jc w:val="center"/></w:pPr>',
    )
    const doc = await parseDocx(await buildDocx({ bodyXml: styled }))
    const box = doc.blocks[0].textboxes?.[0]
    expect(box?.paras[0].styleId).toBeUndefined()
    expect(box?.paras[1].styleId).toBe('KeyPoint')
  })

  it('keeps the anchor paragraph text sharing its paragraph with a textbox as strayRuns', async () => {
    const withHeading = TEXTBOX_PARAGRAPH.replace(
      '<w:p><w:r><mc:AlternateContent',
      '<w:p><w:pPr><w:pStyle w:val="SectionHeading"/></w:pPr><w:r><mc:AlternateContent',
    ).replace(
      '</mc:AlternateContent></w:r></w:p>',
      '</mc:AlternateContent></w:r><w:r><w:t>Objective</w:t></w:r></w:p>',
    )
    const doc = await parseDocx(await buildDocx({ bodyXml: withHeading }))
    const block = doc.blocks[0]
    expect(block.type).toBe('passthrough')
    expect(block.textboxes).toHaveLength(1)
    expect(block.strayRuns?.map((r) => r.text).join('')).toBe('Objective')
    expect(block.strayStyleId).toBe('SectionHeading')
    expect(block.previewText).toContain('Objective')
    // untouched block still saves its original bytes
    expect(block.originalXml).toBe(withHeading)
  })

  it('pins the height of an auto-fit box: drops spAutoFit and round-trips fixed', async () => {
    const autoFitXml = TEXTBOX_PARAGRAPH.replace(
      '<wps:txbx>',
      '<wps:bodyPr><a:spAutoFit/></wps:bodyPr><wps:txbx>',
    )
    const out = patchTextboxSizes(autoFitXml, [{ wPx: null, hPx: 240 }])
    expect(out).toContain('<wp:extent cx="6038850" cy="2286000"/>')
    expect(out).toContain('<a:ext cx="6038850" cy="2286000"/>')
    expect(out).not.toContain('<a:spAutoFit')
    expect(out).toContain('<a:noAutofit/>')

    // reopening now yields a fixed-height box instead of autofit
    const doc = await parseDocx(await buildDocx({ bodyXml: out }))
    const box = doc.blocks[0].textboxes?.[0]
    expect(box?.heightPx).toBe(240)
  })

  it('updates DrawingML and VML fallback heights without changing box styling', () => {
    const withFallbackHeight = TEXTBOX_PARAGRAPH.replace(
      'style="position:absolute"',
      'style="position:absolute;width:475.5pt;height:134.25pt"',
    )
    const out = patchTextboxHeights(withFallbackHeight, [240])

    expect(out).toContain('<wp:extent cx="6038850" cy="2286000"/>')
    expect(out).toContain('<a:ext cx="6038850" cy="2286000"/>')
    expect(out).toContain('width:475.5pt;height:180pt')
    expect(out).toContain('<a:srgbClr val="F5F5F5"/>')
  })

  it('resizes the shape a:ext, never the picture a:ext that sits inside the box', () => {
    // the a:ext replacement was applied to the first a:ext in the drawing, which for a
    // box holding a picture is the picture's own: the image was resized and the box kept
    // its old size, so the edit appeared to do nothing
    const noXform = BOX_WITH_PICTURE(
      '<wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>',
    )
    // the picture is never the thing that gets sized
    for (const [out, cx] of [
      [patchTextboxHeights(noXform, [240]), '6038850'],
      [patchTextboxSizes(noXform, [{ wPx: null, hPx: 240 }]), '6038850'],
      [patchTextboxSizes(noXform, [{ wPx: 300, hPx: 240 }]), '2857500'],
    ] as const) {
      // the frame the shape is placed by is still sized ...
      expect(out).toContain(`<wp:extent cx="${cx}" cy="2286000"/>`)
      // ... and the picture keeps its own size
      expect(out).toContain(PIC_EXT)
      expect(out.match(/<a:ext\b/g)).toHaveLength(1)
    }

    // with a transform of its own the shape is what gets written
    const withXform = BOX_WITH_PICTURE(
      '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="6038850" cy="1704975"/></a:xfrm>' +
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>',
    )
    const sized = patchTextboxSizes(withXform, [{ wPx: 300, hPx: 240 }])
    expect(sized).toContain('<wp:extent cx="2857500" cy="2286000"/>')
    expect(sized).toContain('<a:ext cx="2857500" cy="2286000"/>')
    expect(sized).toContain(PIC_EXT)

    const pairedXform = BOX_WITH_PICTURE(
      '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="6038850" cy="1704975"></a:ext></a:xfrm>' +
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>',
    )
    const pairedSized = patchTextboxSizes(pairedXform, [{ wPx: 300, hPx: 240 }])
    expect(pairedSized).toContain('<a:ext cx="2857500" cy="2286000"/>')
    expect(pairedSized).not.toContain('cy="1704975"')
    expect(pairedSized).toContain(PIC_EXT)
  })

  it('reads the replayed paragraph texts a patch alignment pairs against', () => {
    // a rejected paragraph mark merged the two base paragraphs into one, whose
    // runs still carry the pending run-level insertion as markup
    const replayed =
      '<w:p><w:r><w:drawing><w:txbxContent>' +
      '<w:p><w:r><w:t>First</w:t></w:r>' +
      '<w:ins w:id="8" w:author="Bob" w:date="2026-09-30T08:00:00Z">' +
      '<w:r><w:t xml:space="preserve">Second </w:t></w:r></w:ins></w:p>' +
      '</w:txbxContent></w:drawing></w:r></w:p>'
    expect(textboxParaTexts(replayed)).toEqual([['FirstSecond ']])

    // a pending deletion rides as w:delText, like the display model's del runs
    const withDel =
      '<w:txbxContent><w:p><w:r><w:t xml:space="preserve">kept </w:t></w:r>' +
      '<w:del w:id="7" w:author="Ann" w:date="2026-09-29T12:23:00Z">' +
      '<w:r><w:delText>gone</w:delText></w:r></w:del></w:p></w:txbxContent>'
    expect(textboxParaTexts(withDel)).toEqual([['kept gone']])

    // the VML fallback twin does not consume a box ordinal
    const withFallback =
      '<w:p><mc:AlternateContent><mc:Choice><w:txbxContent><w:p><w:r><w:t>one</w:t></w:r></w:p></w:txbxContent></mc:Choice>' +
      '<mc:Fallback><w:pict><v:textbox><w:txbxContent><w:p><w:r><w:t>one</w:t></w:r></w:p></w:txbxContent></v:textbox></w:pict></mc:Fallback></mc:AlternateContent></w:p>'
    expect(textboxParaTexts(withFallback)).toEqual([['one']])

    // the regrouped patch re-emits the merged paragraph once: index-pairing
    // against the pre-replay structure would keep the merged paragraph and
    // regenerate the absorbed one on top, saving the content twice
    const out = patchTextboxParas(replayed, {
      byIndex: [[{ runs: [{ text: 'First' }, { text: 'Second ' }] }]],
    })
    expect(out.match(/First/g)).toHaveLength(1)
    expect(out.match(/Second/g)).toHaveLength(1)
    expect(out).not.toContain('<w:ins')
  })

  it('regenerates changed paragraphs from rich runs and keeps unchanged bytes', () => {
    const out = patchTextboxParas(TEXTBOX_PARAGRAPH, {
      byIndex: [
        [
          para({
            runs: [
              {
                text: '**Current date:** July 21',
                font: 'Courier New',
                color: '415461',
                sizeHalfPoints: 22,
              },
            ],
          }),
          null, // untouched
        ],
      ],
    })
    expect(out).toContain('<w:t xml:space="preserve">**Current date:** July 21</w:t>')
    expect(out).not.toContain('{Month}')
    // rich run styles regenerated from the Run model
    expect(out).toContain('w:ascii="Courier New"')
    expect(out).toContain('<w:color w:val="415461"/>')
    expect(out).toContain('<w:sz w:val="22"/>')
    // untouched paragraph keeps its original bytes
    expect(out).toContain(
      '<w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>CRITICAL</w:t></w:r>',
    )
    // box shape untouched
    expect(out).toContain('<a:srgbClr val="F5F5F5"/>')
    expect(out).toContain('<a:srgbClr val="CCCCCC"/>')
  })

  it('applies new run formatting (color, bold) to edited paragraphs', () => {
    const out = patchTextboxParas(TEXTBOX_PARAGRAPH, {
      byIndex: [
        [
          para({
            runs: [
              { text: 'red part', color: 'FF0000' },
              { text: ' bold part', bold: true, sizeHalfPoints: 28 },
            ],
          }),
          null,
        ],
      ],
    })
    expect(out).toContain(
      '<w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t xml:space="preserve">red part</w:t></w:r>',
    )
    expect(out).toContain(
      '<w:r><w:rPr><w:b/><w:bCs/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t xml:space="preserve"> bold part</w:t></w:r>',
    )
  })

  it('rewrites, keeps, or removes w:jc according to align', () => {
    const centered = patchTextboxParas(TEXTBOX_PARAGRAPH, {
      byIndex: [[para({ runs: [{ text: 'Hi' }], align: 'center' }), null]],
    })
    expect(centered).toContain(
      '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t xml:space="preserve">Hi</w:t></w:r></w:p>',
    )

    // align undefined keeps the template pPr (second para is centered)
    const kept = patchTextboxParas(TEXTBOX_PARAGRAPH, {
      byIndex: [[null, para({ runs: [{ text: 'STILL', bold: true }] })]],
    })
    expect(kept).toContain(
      '<w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t xml:space="preserve">STILL</w:t></w:r>',
    )

    // align null strips the centered jc from the second paragraph
    const removed = patchTextboxParas(TEXTBOX_PARAGRAPH, {
      byIndex: [[null, para({ runs: [{ text: 'LEFT', bold: true }], align: null })]],
    })
    expect(removed).toContain(
      '<w:p><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t xml:space="preserve">LEFT</w:t></w:r></w:p>',
    )
  })

  it('patches the VML fallback twin with the same paragraphs', () => {
    const out = patchTextboxParas(TEXTBOX_PARAGRAPH, {
      byIndex: [[para({ runs: [{ text: 'NEW' }] }), null]],
    })
    const hits = out.match(/<w:t xml:space="preserve">NEW<\/w:t>/g) ?? []
    expect(hits).toHaveLength(2) // mc:Choice + mc:Fallback
    expect(out).not.toContain('{Month}')
  })

  it('added paragraphs inherit the last original pPr; removed ones drop', () => {
    const out = patchTextboxParas(TEXTBOX_PARAGRAPH, {
      byIndex: [[null, null, para({ runs: [{ text: 'line3', bold: true }] }), para({ runs: [] })]],
    })
    // new paragraph reuses the centered pPr of the last original
    expect(out).toContain(
      '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:bCs/></w:rPr><w:t xml:space="preserve">line3</w:t></w:r></w:p>',
    )
    // empty paragraph keeps pPr only
    expect(out).toContain('<w:p><w:pPr><w:jc w:val="center"/></w:pPr></w:p>')
    const fewer = patchTextboxParas(TEXTBOX_PARAGRAPH, {
      byIndex: [[para({ runs: [{ text: 'only line' }] })]],
    })
    expect(fewer).not.toContain('CRITICAL')
  })

  it('escapes special characters and converts tabs/newlines to OOXML elements', () => {
    const out = patchTextboxParas(TEXTBOX_PARAGRAPH, {
      byIndex: [[para({ runs: [{ text: 'a < b & c\tD\nE' }] }), null]],
    })
    expect(out).toContain(
      '<w:t xml:space="preserve">a &lt; b &amp; c</w:t><w:tab/><w:t xml:space="preserve">D</w:t><w:br/><w:t xml:space="preserve">E</w:t>',
    )
  })

  it('round-trips: patched XML re-parses with the new rich formatting', async () => {
    const patched = patchTextboxParas(TEXTBOX_PARAGRAPH, {
      byIndex: [
        [
          para({
            runs: [{ text: '**Current date:** July 21', font: 'Courier New', color: 'FF0000' }],
          }),
          para({ runs: [{ text: 'IMPORTANT', bold: true, color: '0070C0' }], align: 'center' }),
        ],
      ],
    })
    const doc = await parseDocx(await buildDocx({ bodyXml: patched }))
    const box = doc.blocks[0].textboxes?.[0]
    expect(box?.fill).toBe('F5F5F5')
    expect(box?.borderColor).toBe('CCCCCC')
    expect(box?.paras.map((p) => p.runs.map((r) => r.text).join(''))).toEqual([
      '**Current date:** July 21',
      'IMPORTANT',
    ])
    expect(box?.paras[0].runs[0]).toMatchObject({ font: 'Courier New', color: 'FF0000' })
    expect(box?.paras[1].runs[0]).toMatchObject({ bold: true, color: '0070C0' })
    expect(box?.paras[1].align).toBe('center')
  })

  it('leaves the paragraph untouched when every box is null', () => {
    expect(patchTextboxParas(TEXTBOX_PARAGRAPH, { byIndex: [null] })).toBe(TEXTBOX_PARAGRAPH)
    expect(patchTextboxParas('<w:p><w:r><w:t>plain</w:t></w:r></w:p>', {})).toBe(
      '<w:p><w:r><w:t>plain</w:t></w:r></w:p>',
    )
  })
})

const wspShape = (opts: {
  id?: string
  prst?: string
  txbx?: string
  bodyPr?: string
  fill?: string
}): string =>
  '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  (opts.id !== undefined ? `<wps:cNvPr id="${opts.id}" name="Shape ${opts.id}"/>` : '') +
  '<wps:cNvSpPr/>' +
  '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="1080000"/></a:xfrm>' +
  `<a:prstGeom prst="${opts.prst ?? 'star5'}"><a:avLst/></a:prstGeom>` +
  `<a:solidFill><a:srgbClr val="${opts.fill ?? '4472C4'}"/></a:solidFill></wps:spPr>` +
  (opts.txbx ?? '') +
  (opts.bodyPr ?? '') +
  '</wps:wsp>'

/** anchored drawing holding several shapes (each in its own anchor, one run) */
const drawingParagraph = (shapes: string[]): string =>
  '<w:p><w:r>' +
  shapes
    .map(
      (wsp) =>
        '<w:drawing>' +
        '<wp:anchor behindDoc="0" simplePos="0" locked="0" layoutInCell="1" allowOverlap="1">' +
        '<wp:simplePos x="0" y="0"/><wp:extent cx="1800000" cy="1080000"/>' +
        '<wp:wrapSquare wrapText="bothSides"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
        wsp +
        '</a:graphicData></a:graphic></wp:anchor></w:drawing>',
    )
    .join('') +
  '</w:r></w:p>'

const EMPTY_TXBX = '<wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx>'
const HELLO_TXBX =
  '<wps:txbx><w:txbxContent><w:p><w:r><w:t>hello</w:t></w:r></w:p></w:txbxContent></wps:txbx>'

describe('textbox patch addressing', () => {
  const MIXED = drawingParagraph([
    wspShape({ id: '10', txbx: EMPTY_TXBX }),
    wspShape({ id: '11', txbx: HELLO_TXBX }),
  ])

  it('parse surfaces txbxIndex/shapeId; empty and textless ink shapes stay editable', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: drawingParagraph([wspShape({ id: '7' }), wspShape({ id: '8', txbx: HELLO_TXBX })]),
      }),
    )
    const boxes = doc.blocks[0].textboxes ?? []
    expect(boxes).toHaveLength(2)
    // textless ink shape: no segment to patch, addressable by cNvPr id
    expect(boxes[0]).toMatchObject({ shapeId: '7', vAlign: 'center' })
    expect(boxes[0].txbxIndex).toBeUndefined()
    expect(boxes[0].readOnly).toBeUndefined()
    expect(boxes[1]).toMatchObject({ shapeId: '8', txbxIndex: 0 })
    expect(boxes[1].readOnly).toBeUndefined()
  })

  it('a textless shape without a cNvPr id takes its first text by its drawing', async () => {
    const source = drawingParagraph([wspShape({}), wspShape({ fill: '111111' })])
    const doc = await parseDocx(await buildDocx({ bodyXml: source }))
    const boxes = doc.blocks[0].textboxes ?? []
    expect(boxes.map((b) => [b.readOnly, b.drawingIndex])).toEqual([
      [undefined, 0],
      [undefined, 1],
    ])
    const out = patchTextboxParas(source, {
      inject: [{ drawingIndex: 1, paras: [{ runs: [{ text: 'typed' }] }] }],
    })
    const again = await parseDocx(await buildDocx({ bodyXml: out }))
    expect(again.blocks[0].textboxes?.map((b) => b.paras[0]?.runs[0].text)).toEqual([
      undefined,
      'typed',
    ])
  })

  it('leaves a drawing of several shapes without ids alone', () => {
    const source = drawingParagraph([wspShape({}) + wspShape({})])
    expect(
      patchTextboxParas(source, {
        inject: [{ drawingIndex: 0, paras: [{ runs: [{ text: 'typed' }] }] }],
      }),
    ).toBe(source)
  })

  it('empty w:txbxContent segments still consume an ordinal on both sides', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: MIXED }))
    const boxes = doc.blocks[0].textboxes ?? []
    expect(boxes.map((b) => b.txbxIndex)).toEqual([0, 1])
    expect(boxes[0].readOnly).toBeUndefined() // empty ink box: typing commits

    // patching ordinal 1 must land in the second segment, not the first
    const out = patchTextboxParas(MIXED, {
      byIndex: [undefined, [para({ runs: [{ text: 'edited' }] })]],
    })
    expect(out).toContain('<w:t xml:space="preserve">edited</w:t>')
    expect(out).not.toContain('hello')
    expect(out).toContain('<w:txbxContent><w:p/></w:txbxContent>') // first box untouched
  })

  it('injects a fresh wps:txbx before bodyPr with centered defaults', async () => {
    const source = drawingParagraph([wspShape({ id: '5', bodyPr: '<wps:bodyPr rot="0"/>' })])
    const out = patchTextboxParas(source, {
      inject: [{ shapeId: '5', paras: [{ runs: [{ text: 'typed' }], align: 'center' }] }],
    })
    expect(out).toContain(
      '<wps:txbx><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr>' +
        '<w:r><w:t xml:space="preserve">typed</w:t></w:r></w:p></w:txbxContent></wps:txbx>' +
        '<wps:bodyPr anchor="ctr" rot="0"/>',
    )
    // round-trip: the reopened shape carries the text, centered both ways
    const doc = await parseDocx(await buildDocx({ bodyXml: out }))
    const box = doc.blocks[0].textboxes?.[0]
    expect(box?.paras[0].runs[0].text).toBe('typed')
    expect(box?.paras[0].align).toBe('center')
    expect(box?.vAlign).toBe('center')
    expect(box?.txbxIndex).toBe(0)
  })

  it('inject keeps an explicit anchor and adds bodyPr when missing', () => {
    const anchored = patchTextboxParas(
      drawingParagraph([wspShape({ id: '5', bodyPr: '<wps:bodyPr anchor="t"/>' })]),
      { inject: [{ shapeId: '5', paras: [{ runs: [{ text: 'x' }] }] }] },
    )
    expect(anchored).toContain('<wps:bodyPr anchor="t"/>')
    expect(anchored).not.toContain('anchor="ctr"')

    const noBodyPr = patchTextboxParas(drawingParagraph([wspShape({ id: '5' })]), {
      inject: [{ shapeId: '5', paras: [{ runs: [{ text: 'x' }] }] }],
    })
    expect(noBodyPr).toContain('</w:txbxContent></wps:txbx><wps:bodyPr anchor="ctr"/></wps:wsp>')
  })

  describe.each([undefined, '<wps:bodyPr anchor="t"/>'])(
    'literal first shape text with bodyPr %s',
    (bodyPr) => {
      it.each(['Budget $$', 'Budget $$$$', 'Budget $&', 'Budget $`', "Budget $'", 'Budget 10'])(
        'preserves %s through injection and package reopen',
        async (text) => {
          const source = drawingParagraph([wspShape({ id: '5', bodyPr })])
          const out = patchTextboxParas(source, {
            inject: [{ shapeId: '5', paras: [{ runs: [{ text }] }] }],
          })
          expect(out).toContain(text.replaceAll('&', '&amp;'))
          const doc = await parseDocx(await buildDocx({ bodyXml: out }))
          expect(doc.blocks[0].textboxes?.[0].paras[0].runs[0].text).toBe(text)
          const saved = await saveDocx(doc, [{ kind: 'original', docxIndex: 0 }])
          expect(await packageXmlProblems(saved)).toEqual([])
          const reopened = await parseDocx(saved)
          expect(reopened.blocks[0].textboxes?.[0].paras[0].runs[0].text).toBe(text)
        },
      )
    },
  )

  it('inject onto a shape that already has a txbx rewrites its content instead', () => {
    const out = patchTextboxParas(drawingParagraph([wspShape({ id: '5', txbx: HELLO_TXBX })]), {
      inject: [{ shapeId: '5', paras: [{ runs: [{ text: 'replaced' }] }] }],
    })
    expect(out).toContain('replaced')
    expect(out).not.toContain('hello')
    expect((out.match(/<wps:txbx>/g) ?? []).length).toBe(1)
  })

  it('a shape nested inside another box consumes no ordinal and stays read-only', async () => {
    const inner = wspShape({ id: '30', txbx: HELLO_TXBX })
    const outerTxbx =
      '<wps:txbx><w:txbxContent><w:p><w:r><w:t>outer</w:t></w:r></w:p>' +
      '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="900000" cy="900000"/>' +
      '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      inner +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>' +
      '</w:txbxContent></wps:txbx>'
    const bodyXml = drawingParagraph([
      wspShape({ id: '31', txbx: outerTxbx }),
      wspShape({
        id: '32',
        txbx: '<wps:txbx><w:txbxContent><w:p><w:r><w:t>last</w:t></w:r></w:p></w:txbxContent></wps:txbx>',
      }),
    ])
    const doc = await parseDocx(await buildDocx({ bodyXml }))
    const boxes = doc.blocks[0].textboxes ?? []
    expect(boxes).toHaveLength(3)
    // outer box: commit would flatten the nested shape away
    expect(boxes[0]).toMatchObject({ txbxIndex: 0, readOnly: true })
    // nested box: unaddressable, xmlSegments never sees its segment
    expect(boxes[1].readOnly).toBe(true)
    expect(boxes[1].txbxIndex).toBeUndefined()
    expect(boxes[1].shapeId).toBeUndefined()
    // the box after the nested one still lines up with its top-level segment
    expect(boxes[2]).toMatchObject({ shapeId: '32', txbxIndex: 1 })
    const out = patchTextboxParas(bodyXml, {
      byIndex: [undefined, [para({ runs: [{ text: 'edited' }] })]],
    })
    expect(out).toContain('edited')
    expect(out).not.toContain('last')
    expect(out).toContain('outer')
    expect(out).toContain('hello')
  })

  it('inject targets the shape by id, not by position', () => {
    const out = patchTextboxParas(
      drawingParagraph([wspShape({ id: '20', txbx: HELLO_TXBX }), wspShape({ id: '21' })]),
      { inject: [{ shapeId: '21', paras: [{ runs: [{ text: 'second' }] }] }] },
    )
    expect(out).toContain('hello') // first shape untouched
    expect(out).toContain('second')
    expect(out.indexOf('second')).toBeGreaterThan(out.indexOf('hello'))
  })

  const INLINE_PIC =
    '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
    '<wp:extent cx="259200" cy="244800"/><wp:docPr id="9" name="Checkbox"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic><pic:nvPicPr><pic:cNvPr id="9" name="Checkbox"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="rId10"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="259200" cy="244800"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
    '</a:graphicData></a:graphic></wp:inline></w:drawing>'

  const picParagraphXml = () =>
    TEXTBOX_PARAGRAPH.replaceAll(
      '<w:t>**Current date:** {Month}</w:t></w:r></w:p>',
      `<w:t>**Current date:** {Month}</w:t></w:r><w:r>${INLINE_PIC}</w:r></w:p>`,
    )

  it('keeps inline pictures inside textbox paragraphs as run images', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: picParagraphXml(), withImage: true }))
    const box = doc.blocks[0].textboxes?.[0]
    const img = box?.paras[0].runs.find((r) => r.image)?.image
    expect(img?.dataUrl.startsWith('data:image/png')).toBe(true)
    expect(img?.xml).toContain('r:embed="rId10"')
    expect(img?.widthPx).toBe(27.21) // 259200 EMU / 9525
  })

  it('round-trips an inline picture when its textbox paragraph is regenerated', async () => {
    const xml = picParagraphXml()
    const doc = await parseDocx(await buildDocx({ bodyXml: xml, withImage: true }))
    const box = doc.blocks[0].textboxes?.[0]
    expect(box?.txbxIndex).toBe(0)
    // unchanged commit: paragraph rebuilt from the parsed runs keeps the drawing
    const out = patchTextboxParas(xml, {
      byIndex: [box!.paras.map((p) => para({ runs: p.runs, align: p.align ?? null }))],
    })
    expect(out).toContain(INLINE_PIC)
    expect(out).toContain('**Current date:** {Month}')
    expect(out).toContain('CRITICAL')
    // untouched box: original bytes kept verbatim
    expect(patchTextboxParas(xml, { byIndex: [undefined] })).toBe(xml)
  })
})

describe('rawPprOfParagraph depth scan (#2892)', () => {
  const pPrOf = (pXml: string) => rawPprOfParagraph(pXml)

  it('keeps the whole pPr when the old pPr is a self-closing pair with a space', () => {
    // <w:pPr /> (space before the slash) matches the open-tag regex, so the
    // depth scan must treat it as complete instead of nesting one level deeper
    const p =
      '<w:p><w:pPr><w:jc w:val="center"/>' +
      '<w:pPrChange w:id="41" w:author="R"><w:pPr /></w:pPrChange>' +
      '</w:pPr><w:r/></w:p>'
    expect(pPrOf(p)).toBe(
      '<w:pPr><w:jc w:val="center"/>' +
        '<w:pPrChange w:id="41" w:author="R"><w:pPr /></w:pPrChange></w:pPr>',
    )
  })

  it('reads the no-space self-closing old pPr and the outer one the same way', () => {
    const p =
      '<w:p><w:pPr><w:jc w:val="center"/>' +
      '<w:pPrChange w:id="41" w:author="R"><w:pPr/></w:pPrChange>' +
      '</w:pPr><w:r/></w:p>'
    expect(pPrOf(p)).toBe(
      '<w:pPr><w:jc w:val="center"/>' +
        '<w:pPrChange w:id="41" w:author="R"><w:pPr/></w:pPrChange></w:pPr>',
    )
    expect(pPrOf('<w:p><w:pPr/></w:p>')).toBe('<w:pPr/>')
    expect(pPrOf('<w:p><w:pPr /></w:p>')).toBe('<w:pPr />')
    expect(pPrOf('<w:p><w:r/></w:p>')).toBe('')
  })

  it('the empty-pair old pPr still nests one level and closes cleanly', () => {
    const p =
      '<w:p><w:pPr><w:jc w:val="center"/>' +
      '<w:pPrChange w:id="41" w:author="R"><w:pPr></w:pPr></w:pPrChange>' +
      '</w:pPr><w:r/></w:p>'
    expect(pPrOf(p)).toBe(
      '<w:pPr><w:jc w:val="center"/>' +
        '<w:pPrChange w:id="41" w:author="R"><w:pPr></w:pPr></w:pPrChange></w:pPr>',
    )
  })
})
