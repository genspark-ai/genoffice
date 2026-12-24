import { describe, expect, it } from 'vitest'
import { buildLineParagraphXml, patchTextboxSizes } from '../src/generate'
import { parseDocx } from '../src/parse'
import { buildDocx } from './helpers/build-docx'

describe('line shapes', () => {
  it('builds stroke-only connector xml with arrow ends', () => {
    const xml = buildLineParagraphXml({ kind: 'lineArrowDouble', id: 7 })
    expect(xml).toContain('prst="straightConnector1"')
    expect(xml).toContain('<a:headEnd type="triangle"/>')
    expect(xml).toContain('<a:tailEnd type="triangle"/>')
    expect(xml).toContain('<a:noFill/>')
    expect(xml).not.toContain('<w:txbxContent')
  })

  it('patches extents of line drawings (no text body)', () => {
    const xml = buildLineParagraphXml({ kind: 'line', widthEmu: 1800000, heightEmu: 114300 })
    const out = patchTextboxSizes(xml, [{ wPx: 300, hPx: 20 }])
    expect(out).toContain(`cx="${300 * 9525}"`)
    expect(out).toContain(`cy="${20 * 9525}"`)
  })

  it('round-trips through parse as a readOnly display box', async () => {
    const paragraph = buildLineParagraphXml({
      kind: 'lineArrow',
      widthEmu: 1905000,
      heightEmu: 114300,
    })
    const doc = await parseDocx(await buildDocx({ bodyXml: paragraph }))
    const box = doc.blocks.find((b) => b.textboxes?.length)?.textboxes?.[0]
    expect(box).toBeTruthy()
    expect(box!.prst).toBe('lineArrow')
    expect(box!.readOnly).toBe(true)
    expect(box!.widthPx).toBe(200)
    expect(box!.heightPx).toBe(12)
    expect(box!.paras).toEqual([])
  })

  it('reads a theme stroke colour and a dash off the line itself', async () => {
    const paragraph = buildLineParagraphXml({ kind: 'line' }).replace(
      /<a:ln\b[^>]*>[\s\S]*?<\/a:ln>/,
      '<a:ln w="19050"><a:solidFill><a:schemeClr val="lt1"><a:lumMod val="75000"/></a:schemeClr>' +
        '</a:solidFill><a:prstDash val="sysDash"/></a:ln>',
    )
    expect(paragraph).toContain('sysDash')
    const doc = await parseDocx(await buildDocx({ bodyXml: paragraph }))
    const box = doc.blocks.find((b) => b.textboxes?.length)?.textboxes?.[0]
    expect(box).toMatchObject({ borderColor: 'BFBFBF', borderDash: 'dashed', borderWidthPx: 2 })
  })

  const boxOf = async (paragraph: string, themeXml?: string) => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml: paragraph,
        ...(themeXml
          ? {
              extraParts: [
                {
                  path: 'word/theme/theme1.xml',
                  xml: themeXml,
                  contentType: 'application/vnd.openxmlformats-officedocument.theme+xml',
                },
              ],
            }
          : {}),
      }),
    )
    return doc.blocks.find((b) => b.textboxes?.length)?.textboxes?.[0]
  }
  const LN_REF = '<wps:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef></wps:style>'

  it('an outline without a width takes the width of the theme line style it references', async () => {
    const paragraph = buildLineParagraphXml({ kind: 'lineArrowDouble' })
      .replace(/<a:ln w="\d+">/, '<a:ln>')
      .replace('<wps:bodyPr/>', `${LN_REF}<wps:bodyPr/>`)
    // no theme part: Office's first line style, 0.5pt
    expect(await boxOf(paragraph)).toMatchObject({ prst: 'lineArrowDouble', borderWidthPx: 0.67 })
    const theme =
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements>' +
      '<a:clrScheme name="t"><a:dk1><a:srgbClr val="000000"/></a:dk1></a:clrScheme>' +
      '<a:fmtScheme><a:lnStyleLst><a:ln w="19050"><a:solidFill/></a:ln><a:ln w="25400"/>' +
      '</a:lnStyleLst></a:fmtScheme></a:themeElements></a:theme>'
    expect((await boxOf(paragraph, theme))?.borderWidthPx).toBe(2)
    // the line's own width wins
    const own = paragraph.replace('<a:ln>', '<a:ln w="9525">')
    expect((await boxOf(own, theme))?.borderWidthPx).toBe(1)
    // a theme line style that states no width is 9525 EMU wide
    const bare = theme.replace(' w="19050"', '')
    expect((await boxOf(paragraph, bare))?.borderWidthPx).toBe(1)
  })

  it('a line without a width and without a line style keeps no width', async () => {
    const paragraph = buildLineParagraphXml({ kind: 'line' }).replace(/<a:ln w="\d+">/, '<a:ln>')
    expect((await boxOf(paragraph))?.borderWidthPx).toBeUndefined()
  })

  it('marks a zero-height line as level on its own y, not one with a real extent', async () => {
    const flat = buildLineParagraphXml({ kind: 'lineArrow', heightEmu: 114300 }).replace(
      'cy="114300"/></a:xfrm>',
      'cy="0"/></a:xfrm>',
    )
    expect(await boxOf(flat)).toMatchObject({ heightPx: 12, lineFlat: true })
    const banded = await boxOf(buildLineParagraphXml({ kind: 'lineArrow', heightEmu: 114300 }))
    expect(banded?.heightPx).toBe(12)
    expect(banded?.lineFlat).toBeUndefined()
  })

  it('reads a pattern-filled stroke as its preset over the foreground colour', async () => {
    const paragraph = buildLineParagraphXml({ kind: 'line' }).replace(
      /<a:ln\b[^>]*>[\s\S]*?<\/a:ln>/,
      '<a:ln w="38100"><a:pattFill prst="wdUpDiag"><a:fgClr><a:srgbClr val="112233"/></a:fgClr>' +
        '<a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill></a:ln>',
    )
    expect(await boxOf(paragraph)).toMatchObject({
      prst: 'line',
      borderColor: '112233',
      borderWidthPx: 4,
      borderPattern: { prst: 'wdUpDiag', bg: 'FFFFFF' },
    })
  })

  it('reads the adjustments and the arrow ends of an open preset outline', async () => {
    const { buildShapeParagraphXml } = await import('../src/generate')
    const paragraph = buildShapeParagraphXml({ prst: 'arc', borderHex: '000000' })
      .replace(
        '<a:prstGeom prst="arc"><a:avLst/>',
        '<a:prstGeom prst="arc"><a:avLst><a:gd name="adj1" fmla="val 19019818"/>' +
          '<a:gd name="adj2" fmla="val 87460"/></a:avLst>',
      )
      .replace(
        /<a:ln w="12700">([\s\S]*?)<\/a:ln>/,
        '<a:ln w="9525">$1<a:headEnd type="triangle"/><a:tailEnd type="none"/></a:ln>',
      )
    const arc = await boxOf(paragraph)
    expect(arc).toMatchObject({
      prst: 'arc',
      prstAdjust: { adj1: 19019818, adj2: 87460 },
      lineEnds: 'head',
      borderWidthPx: 1,
    })
    // med / med is the default and an end without an arrow has no size
    expect(arc?.lineEndSizes).toBeUndefined()
    const sized = paragraph.replace(
      '<a:headEnd type="triangle"/><a:tailEnd type="none"/>',
      '<a:headEnd type="triangle" w="sm" len="med"/><a:tailEnd type="none" w="lg" len="lg"/>',
    )
    expect((await boxOf(sized))?.lineEndSizes).toEqual({ head: { w: 'sm' } })
    const plain = await boxOf(buildShapeParagraphXml({ prst: 'arc', borderHex: '000000' }))
    expect(plain?.prstAdjust).toBeUndefined()
    expect(plain?.lineEnds).toBeUndefined()
    // the generated shape states its 1pt outline
    expect(plain?.borderWidthPx).toBe(1.33)
    // another preset keeps the default adjusts: only the arc's are read
    const pie = paragraph.replace('prst="arc"', 'prst="pie"')
    expect((await boxOf(pie))?.prstAdjust).toBeUndefined()
    // a shape that only names the theme line style takes that style's width
    const themed = buildShapeParagraphXml({ prst: 'arc' }).replace('<a:ln w="12700">', '<a:ln>')
    expect((await boxOf(themed))?.borderWidthPx).toBe(1.33)
  })
})

describe('patchShapeStyles', () => {
  it('recolors fill and outline of a generated shape', async () => {
    const { buildShapeParagraphXml } = await import('../src/generate')
    const { patchShapeStyles } = await import('../src/generate')
    const xml = buildShapeParagraphXml({
      prst: 'heart',
      fillHex: '4472C4',
      borderHex: '2F5496',
      withTextbox: true,
    })
    const out = patchShapeStyles(xml, [{ fillHex: 'FF0000', borderHex: '00B050' }])
    expect(out).toContain('<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>')
    expect(out).toContain(
      '<a:ln w="12700"><a:solidFill><a:srgbClr val="00B050"/></a:solidFill></a:ln>',
    )
    expect(out).not.toContain('4472C4')
  })

  it('clears fill to noFill and keeps the outline', async () => {
    const { buildShapeParagraphXml, patchShapeStyles } = await import('../src/generate')
    const xml = buildShapeParagraphXml({
      prst: 'rect',
      fillHex: '4472C4',
      borderHex: '2F5496',
      withTextbox: true,
    })
    const out = patchShapeStyles(xml, [{ fillHex: null }])
    expect(out).toContain('<a:noFill/>')
    expect(out).toContain('2F5496')
  })

  it('recolors a line stroke', async () => {
    const { patchShapeStyles } = await import('../src/generate')
    const xml = buildLineParagraphXml({ kind: 'lineArrow' })
    const out = patchShapeStyles(xml, [{ borderHex: 'FF0000' }])
    expect(out).toContain('<a:srgbClr val="FF0000"/>')
    expect(out).toContain('<a:noFill/>')
  })
})
