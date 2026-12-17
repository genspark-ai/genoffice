import { describe, expect, it } from 'vitest'
import {
  applySectionSettings,
  applySectionStartType,
  defaultSectPrXml,
  PAGE_MARK,
  parseDocx,
  readSections,
  readSectionSettings,
  saveDocx,
  sectionSettingsFromXml,
  type SaveBlock,
} from '../src/index'
import { buildDocx } from './helpers/build-docx'

const P = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`

/** Paragraph-level sectPr (section break): landscape A4 + narrow margins + optional continuous */
const sectBreakPara = (
  opts: { landscape?: boolean; continuous?: boolean; extra?: string } = {},
) => {
  const size = opts.landscape
    ? '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
    : '<w:pgSz w:w="11906" w:h="16838"/>'
  return (
    '<w:p><w:pPr><w:sectPr>' +
    (opts.continuous ? '<w:type w:val="continuous"/>' : '') +
    size +
    '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="708" w:footer="708" w:gutter="0"/>' +
    (opts.extra ?? '') +
    '</w:sectPr></w:pPr></w:p>'
  )
}

describe('readSections enumerates all sections', () => {
  it('single-section document: one section covers all blocks, trailing sectPr provides settings', async () => {
    const parsed = await parseDocx(await buildDocx({ bodyXml: P('a') + P('b') }))
    const sections = readSections(parsed)
    expect(sections.length).toBe(1)
    expect(sections[0].firstBlockIndex).toBe(0)
    expect(sections[0].settings.pageWidth).toBe(11906)
    expect(sections[0].startType).toBe('nextPage')
    expect(sections[0].settings).toEqual(readSectionSettings(parsed))
  })

  it('two sections: paragraph-level sectPr ends section 1 with correct block ranges', async () => {
    const bodyXml = P('第一节') + sectBreakPara({ landscape: true }) + P('第二节') + P('尾段')
    const parsed = await parseDocx(await buildDocx({ bodyXml }))
    const sections = readSections(parsed)
    expect(sections.length).toBe(2)
    // Section 1: block 0 (paragraph) + block 1 (section-break paragraph), landscape narrow margins
    expect(sections[0].firstBlockIndex).toBe(0)
    expect(sections[0].lastBlockIndex).toBe(1)
    expect(sections[0].settings.orientation).toBe('landscape')
    expect(sections[0].settings.pageWidth).toBe(16838)
    expect(sections[0].settings.marginTop).toBe(720)
    // Section 2: blocks 2..3 + the trailing hidden section-properties block, portrait A4 default margins
    expect(sections[1].firstBlockIndex).toBe(2)
    expect(sections[1].settings.orientation).toBe('portrait')
    expect(sections[1].settings.pageWidth).toBe(11906)
    expect(sections[1].settings.marginTop).toBe(1440)
    expect(sections[1].firstBlockIndex).toBe(sections[0].lastBlockIndex + 1)
  })

  it('fractional pgMar / pgSz / cols values round to whole twips instead of falling back', () => {
    const settings = sectionSettingsFromXml(
      '<w:sectPr><w:pgSz w:w="12240.4" w:h="15840.6"/>' +
        '<w:pgMar w:top="686.39404296875" w:right="1344.12" w:bottom="769.61" w:left="1987.19970703125" w:header="708.5" w:footer="707.4" w:gutter="0"/>' +
        '<w:cols w:num="3" w:space="0.5" w:equalWidth="0"><w:col w:w="2140.2" w:space="0"/><w:col w:w="2140.2" w:space="0"/><w:col w:w="2140.2"/></w:cols></w:sectPr>',
    )
    expect(settings.pageWidth).toBe(12240)
    expect(settings.pageHeight).toBe(15841)
    expect(settings.marginTop).toBe(686)
    expect(settings.marginRight).toBe(1344)
    expect(settings.marginBottom).toBe(770)
    expect(settings.marginLeft).toBe(1987)
    expect(settings.headerDist).toBe(709)
    expect(settings.footerDist).toBe(707)
    expect(settings.colSpace).toBe(1)
    expect(settings.colWidths).toEqual([2140, 2140, 2140])
  })

  it('applySectionSettings writes the document grid type and leaves an unchanged grid alone', () => {
    const sectPr =
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' +
      '<w:cols w:space="720"/><w:docGrid w:linePitch="312" w:charSpace="-820"/></w:sectPr>'
    const settings = sectionSettingsFromXml(sectPr)
    expect(settings.docGrid).toEqual({ type: 'default', linePitch: 312, charSpace: -820 })
    expect(applySectionSettings(sectPr, settings)).toBe(sectPr)
    const lines = applySectionSettings(sectPr, {
      ...settings,
      docGrid: { ...settings.docGrid!, type: 'lines' },
    })
    expect(lines).toContain('<w:docGrid w:type="lines" w:linePitch="312" w:charSpace="-820"/>')
    // back to no grid: the attribute goes, the pitch the file had stays
    const read = sectionSettingsFromXml(lines)
    expect(
      applySectionSettings(lines, { ...read, docGrid: { ...read.docGrid!, type: 'default' } }),
    ).toBe(sectPr)
    // a paired tag is the same grid: rewritten in place, not joined by a second one
    const paired = sectPr.replace(/(<w:docGrid[^>]*)\/>/, '$1></w:docGrid>')
    const pairedLines = applySectionSettings(paired, {
      ...sectionSettingsFromXml(paired),
      docGrid: { type: 'lines', linePitch: 312, charSpace: -820 },
    })
    expect(pairedLines.match(/<w:docGrid/g)).toHaveLength(1)
    expect(pairedLines).toContain(
      '<w:docGrid w:type="lines" w:linePitch="312" w:charSpace="-820"/>',
    )
    // a section without the tag gets one, with a line pitch, where the schema has it
    const bare = sectPr.replace(/<w:docGrid[^>]*\/>/, '<w:printerSettings r:id="rId9"/>')
    const made = applySectionSettings(bare, {
      ...sectionSettingsFromXml(bare),
      docGrid: { type: 'linesAndChars' },
    })
    expect(made).toContain(
      '<w:docGrid w:type="linesAndChars" w:linePitch="360"/><w:printerSettings r:id="rId9"/>',
    )
  })

  it('applySectionSettings writes a changed line pitch and each column gap', () => {
    const sectPr =
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' +
      '<w:cols w:num="3" w:space="720" w:equalWidth="0"><w:col w:w="2000" w:space="360"/><w:col w:w="3000" w:space="500"/><w:col w:w="3500"/></w:cols>' +
      '<w:docGrid w:type="lines" w:linePitch="312" w:charSpace="-820"/></w:sectPr>'
    const settings = sectionSettingsFromXml(sectPr)
    expect(settings.colWidths).toEqual([2000, 3000, 3500])
    expect(settings.colSpaces).toEqual([360, 500])
    expect(applySectionSettings(sectPr, settings)).toBe(sectPr)
    const pitched = applySectionSettings(sectPr, {
      ...settings,
      docGrid: { ...settings.docGrid!, linePitch: 480 },
    })
    expect(pitched).toContain('<w:docGrid w:type="lines" w:charSpace="-820" w:linePitch="480"/>')
    expect(sectionSettingsFromXml(pitched).docGrid).toEqual({
      type: 'lines',
      linePitch: 480,
      charSpace: -820,
    })
    // a changed character pitch is written, none is written by leaving the attribute out
    const spaced820 = applySectionSettings(sectPr, {
      ...settings,
      docGrid: { ...settings.docGrid!, type: 'linesAndChars', charSpace: 532 },
    })
    expect(spaced820).toContain(
      '<w:docGrid w:type="linesAndChars" w:linePitch="312" w:charSpace="532"/>',
    )
    const defaultPitch = applySectionSettings(spaced820, {
      ...sectionSettingsFromXml(spaced820),
      docGrid: { type: 'linesAndChars', linePitch: 312, charSpace: 0 },
    })
    expect(defaultPitch).toContain('<w:docGrid w:type="linesAndChars" w:linePitch="312"/>')
    // a gap changed with the widths kept: the list is rewritten with it
    const spaced = applySectionSettings(sectPr, { ...settings, colSpaces: [360, 900] })
    expect(spaced).toContain(
      '<w:cols w:num="3" w:space="720" w:equalWidth="0"><w:col w:w="2000" w:space="360"/><w:col w:w="3000" w:space="900"/><w:col w:w="3500"/></w:cols>',
    )
    expect(sectionSettingsFromXml(spaced).colSpaces).toEqual([360, 900])
    // widths without gaps of their own take the section's gap after each column
    const { colSpaces: _gaps, ...plain } = settings
    expect(applySectionSettings(sectPr, { ...plain, colWidths: [2500, 2500, 3500] })).toContain(
      '<w:col w:w="2500" w:space="720"/><w:col w:w="2500" w:space="720"/><w:col w:w="3500"/>',
    )
  })

  it('applySectionSettings rewrites fractional pgMar / cols attributes in place', () => {
    const sectPr =
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
      '<w:pgMar w:top="686.39" w:right="1344.12" w:bottom="769.61" w:left="1987.2" w:header="708.5" w:footer="707.4" w:gutter="0"/>' +
      '<w:cols w:num="2.0" w:space="425.6"/></w:sectPr>'
    const settings = sectionSettingsFromXml(sectPr)
    const out = applySectionSettings(sectPr, { ...settings, marginLeft: 1800, colSpace: 300 })
    expect(out).toContain(
      '<w:pgMar w:top="686" w:right="1344" w:bottom="770" w:left="1800" w:header="709" w:footer="707" w:gutter="0"/>',
    )
    expect(out).toContain('<w:cols w:num="2" w:space="300"/>')
    expect(out.match(/w:space=/g)).toHaveLength(1)

    const paired =
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="708" w:footer="708" w:gutter="0"/>' +
      '<w:cols w:num="3.0" w:space="0.4" w:equalWidth="0"><w:col w:w="2140.2" w:space="0"/><w:col w:w="2140.2" w:space="0"/><w:col w:w="2140.2"/></w:cols></w:sectPr>'
    const kept = applySectionSettings(paired, sectionSettingsFromXml(paired))
    expect(kept).toContain(
      '<w:cols w:num="3" w:space="0" w:equalWidth="0"><w:col w:w="2140" w:space="0"/><w:col w:w="2140" w:space="0"/><w:col w:w="2140"/></w:cols>',
    )
  })

  it('the page vertical alignment is written in schema order, replaced and removed', async () => {
    const { sectionSettingsFromXml } = await import('../src/index')
    const sectPr =
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>' +
      '<w:cols w:space="720"/><w:titlePg/><w:docGrid w:linePitch="360"/></w:sectPr>'
    const settings = sectionSettingsFromXml(sectPr)
    expect(applySectionSettings(sectPr, settings)).toBe(sectPr)
    const centred = applySectionSettings(sectPr, { ...settings, vAlign: 'center' })
    expect(centred).toContain('<w:cols w:space="720"/><w:vAlign w:val="center"/><w:titlePg/>')
    const read = sectionSettingsFromXml(centred)
    expect(read.vAlign).toBe('center')
    const bottom = applySectionSettings(centred, { ...read, vAlign: 'bottom' })
    expect(bottom.match(/<w:vAlign/g)).toHaveLength(1)
    expect(bottom).toContain('<w:vAlign w:val="bottom"/>')
    expect(applySectionSettings(bottom, { ...read, vAlign: 'top' })).toBe(sectPr)
    expect(applySectionSettings(bottom, { ...read, vAlign: undefined })).toBe(sectPr)
  })

  it('the text flow is written in schema order, replaced and removed', async () => {
    const { sectionSettingsFromXml } = await import('../src/index')
    const sectPr =
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>' +
      '<w:cols w:space="720"/><w:titlePg/><w:docGrid w:linePitch="360"/></w:sectPr>'
    const settings = sectionSettingsFromXml(sectPr)
    const vertical = applySectionSettings(sectPr, { ...settings, textDirection: 'tbRl' })
    expect(vertical).toContain('<w:titlePg/><w:textDirection w:val="tbRl"/><w:docGrid')
    const read = sectionSettingsFromXml(vertical)
    expect(read.textDirection).toBe('tbRl')
    expect(applySectionSettings(vertical, read)).toBe(vertical)
    const rotated = applySectionSettings(vertical, { ...read, textDirection: 'tbRlV' })
    expect(rotated.match(/<w:textDirection/g)).toHaveLength(1)
    expect(rotated).toContain('<w:textDirection w:val="tbRlV"/>')
    expect(applySectionSettings(rotated, { ...read, textDirection: 'lrTb' })).toBe(sectPr)
    expect(applySectionSettings(rotated, { ...read, textDirection: undefined })).toBe(sectPr)
    // a section without the other late children, and a paired spelling
    expect(applySectionSettings('<w:sectPr/>', { ...settings, textDirection: 'tbRl' })).toContain(
      '<w:textDirection w:val="tbRl"/></w:sectPr>',
    )
    const paired = sectPr.replace(
      '<w:docGrid',
      '<w:textDirection w:val="btLr"></w:textDirection><w:docGrid',
    )
    expect(
      applySectionSettings(paired, { ...sectionSettingsFromXml(paired), textDirection: undefined }),
    ).toBe(sectPr)
  })

  it('suppress endnotes is read, written in schema order and removed', async () => {
    const { sectionSettingsFromXml } = await import('../src/index')
    const sectPr =
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>' +
      '<w:cols w:space="720"/><w:vAlign w:val="center"/><w:titlePg/><w:docGrid w:linePitch="360"/></w:sectPr>'
    const settings = sectionSettingsFromXml(sectPr)
    expect(settings.noEndnote).toBeUndefined()
    const on = applySectionSettings(sectPr, { ...settings, noEndnote: true })
    expect(on).toContain('<w:vAlign w:val="center"/><w:noEndnote/><w:titlePg/>')
    const read = sectionSettingsFromXml(on)
    expect(read.noEndnote).toBe(true)
    expect(applySectionSettings(on, read)).toBe(on)
    expect(applySectionSettings(on, { ...read, noEndnote: false })).toBe(sectPr)
    expect(applySectionSettings(on, { ...read, noEndnote: undefined })).toBe(sectPr)
    expect(applySectionSettings('<w:sectPr/>', { ...settings, noEndnote: true })).toContain(
      '<w:noEndnote/></w:sectPr>',
    )
    // an explicit off value reads as off and stays as the file has it
    const off = sectPr.replace('<w:titlePg/>', '<w:noEndnote w:val="0"/><w:titlePg/>')
    expect(sectionSettingsFromXml(off).noEndnote).toBeUndefined()
    expect(applySectionSettings(off, sectionSettingsFromXml(off))).toBe(off)
    const paired = sectPr.replace('<w:titlePg/>', '<w:noEndnote></w:noEndnote><w:titlePg/>')
    expect(sectionSettingsFromXml(paired).noEndnote).toBe(true)
    expect(
      applySectionSettings(paired, { ...sectionSettingsFromXml(paired), noEndnote: false }),
    ).toBe(sectPr)
  })

  it('w:formProt off is read per section, written after cols and removed to protect', async () => {
    const { sectionSettingsFromXml } = await import('../src/index')
    const sectPr =
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>' +
      '<w:cols w:space="720"/><w:vAlign w:val="center"/><w:docGrid w:linePitch="360"/></w:sectPr>'
    const settings = sectionSettingsFromXml(sectPr)
    expect(settings.formProt).toBeUndefined()
    const open = applySectionSettings(sectPr, { ...settings, formProt: false })
    expect(open).toContain(
      '<w:cols w:space="720"/><w:formProt w:val="0"/><w:vAlign w:val="center"/>',
    )
    const read = sectionSettingsFromXml(open)
    expect(read.formProt).toBe(false)
    expect(applySectionSettings(open, read)).toBe(open)
    expect(applySectionSettings(open, { ...read, formProt: undefined })).toBe(sectPr)
    // the spellings Word and other producers write for an open section stay as the file has them
    for (const val of ['false', 'off']) {
      const spelled = sectPr.replace('<w:vAlign', `<w:formProt w:val="${val}"/><w:vAlign`)
      expect(sectionSettingsFromXml(spelled).formProt).toBe(false)
      expect(applySectionSettings(spelled, sectionSettingsFromXml(spelled))).toBe(spelled)
    }
    // an element that is on, or absent, protects the section
    const on = sectPr.replace('<w:vAlign', '<w:formProt w:val="true"/><w:vAlign')
    expect(sectionSettingsFromXml(on).formProt).toBeUndefined()
    expect(applySectionSettings(on, sectionSettingsFromXml(on))).toBe(on)
    expect(applySectionSettings(on, { ...sectionSettingsFromXml(on), formProt: false })).toBe(open)
  })

  it('line numbering is written in schema order, replaced and removed', async () => {
    const { sectionSettingsFromXml } = await import('../src/index')
    const sectPr =
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>' +
      '<w:pgNumType w:start="3"/><w:cols w:space="720"/></w:sectPr>'
    const settings = sectionSettingsFromXml(sectPr)
    const on = applySectionSettings(sectPr, {
      ...settings,
      lineNumbers: { countBy: 1, start: 1, restart: 'continuous' },
    })
    expect(on).toContain(
      'w:gutter="0"/><w:lnNumType w:countBy="1" w:restart="continuous"/><w:pgNumType',
    )
    const read = sectionSettingsFromXml(on)
    expect(read.lineNumbers).toEqual({ countBy: 1, start: 1, restart: 'continuous' })
    // unchanged numbering leaves the tag the file has
    expect(applySectionSettings(on, read)).toBe(on)
    const every5 = applySectionSettings(on, {
      ...read,
      lineNumbers: { countBy: 5, start: 10, distance: 360, restart: 'newPage' },
    })
    expect(every5.match(/<w:lnNumType/g)).toHaveLength(1)
    expect(every5).toContain(
      '<w:lnNumType w:countBy="5" w:start="9" w:distance="360" w:restart="newPage"/>',
    )
    expect(sectionSettingsFromXml(every5).lineNumbers).toEqual({
      countBy: 5,
      start: 10,
      distance: 360,
      restart: 'newPage',
    })
    expect(applySectionSettings(every5, { ...read, lineNumbers: undefined })).toBe(sectPr)
  })

  it('columns added to a section with line numbering land after it', async () => {
    const { sectionSettingsFromXml } = await import('../src/index')
    const sectPr =
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>' +
      '</w:sectPr>'
    const out = applySectionSettings(sectPr, {
      ...sectionSettingsFromXml(sectPr),
      columns: 2,
      lineNumbers: { countBy: 1, start: 1, restart: 'newPage' },
    })
    expect(out).toMatch(/<w:pgMar[^>]*\/><w:lnNumType[^>]*\/><w:cols w:num="2"[^>]*\/><\/w:sectPr>/)
    const numbered = sectPr.replace('</w:sectPr>', '<w:pgNumType w:start="3"/></w:sectPr>')
    expect(
      applySectionSettings(numbered, { ...sectionSettingsFromXml(numbered), columns: 3 }),
    ).toMatch(/<w:pgNumType w:start="3"\/><w:cols w:num="3"[^>]*\/><\/w:sectPr>/)
    // the same tags written as an element pair count as well
    const paired = sectPr.replace(
      '</w:sectPr>',
      '<w:lnNumType w:countBy="1"></w:lnNumType><w:pgNumType w:start="3"></w:pgNumType></w:sectPr>',
    )
    expect(applySectionSettings(paired, { ...sectionSettingsFromXml(paired), columns: 2 })).toMatch(
      /<\/w:pgNumType><w:cols w:num="2"[^>]*\/><\/w:sectPr>/,
    )
  })

  it('w:rtlGutter puts the gutter in the right margin; the section direction alone does not', () => {
    const sectPr = (flags: string) =>
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="720" w:footer="720" w:gutter="1440"/>' +
      `<w:cols w:space="720"/>${flags}</w:sectPr>`
    const rtl = sectionSettingsFromXml(sectPr('<w:bidi/><w:rtlGutter/>'))
    expect(rtl).toMatchObject({
      marginLeft: 1800,
      marginRight: 1800 + 1440,
      gutter: 1440,
      rtlGutter: true,
    })
    expect(applySectionSettings(sectPr('<w:bidi/><w:rtlGutter/>'), rtl)).toContain(
      'w:right="1800" w:bottom="1440" w:left="1800"',
    )
    expect(applySectionSettings(sectPr('<w:rtlGutter/>'), { ...rtl, marginRight: 100 })).toContain(
      'w:right="0"',
    )
    const bidiOnly = sectionSettingsFromXml(sectPr('<w:bidi/>'))
    expect(bidiOnly).toMatchObject({ marginLeft: 1800 + 1440, marginRight: 1800 })
    expect(bidiOnly.rtlGutter).toBeUndefined()
    const atTop = sectionSettingsFromXml(sectPr('<w:rtlGutter/>'), { gutterAtTop: true })
    expect(atTop).toMatchObject({ marginTop: 1440 + 1440, marginLeft: 1800, marginRight: 1800 })
  })

  it('negative pgMar top/bottom: absolute value, marked fixed, sign restored on save; gutter widens the left margin', () => {
    const sectPr =
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="-1530" w:right="1710" w:bottom="-1710" w:left="4003" w:header="720" w:footer="720" w:gutter="245"/></w:sectPr>'
    const settings = sectionSettingsFromXml(sectPr)
    expect(settings).toMatchObject({
      marginTop: 1530,
      marginBottom: 1710,
      marginTopFixed: true,
      marginBottomFixed: true,
      marginLeft: 4003 + 245,
      gutter: 245,
      headerDist: 720,
      footerDist: 720,
    })
    expect(applySectionSettings(sectPr, settings)).toContain(
      '<w:pgMar w:top="-1530" w:right="1710" w:bottom="-1710" w:left="4003"',
    )
    const plain = sectionSettingsFromXml(
      sectPr.replace('-1530', '1530').replace('-1710', '1710').replace('w:gutter="245"', ''),
    )
    expect(plain.marginTopFixed).toBeUndefined()
    expect(plain.marginBottomFixed).toBeUndefined()
    expect(plain.gutter).toBeUndefined()
    expect(plain.marginLeft).toBe(4003)
    const atTop = sectionSettingsFromXml(sectPr, { gutterAtTop: true })
    expect(atTop).toMatchObject({ marginTop: 1530 + 245, marginLeft: 4003, gutterAtTop: true })
    expect(applySectionSettings(sectPr, atTop)).toContain(
      '<w:pgMar w:top="-1530" w:right="1710" w:bottom="-1710" w:left="4003"',
    )
    // a user margin smaller than the folded gutter writes 0, never a negative value
    expect(applySectionSettings(sectPr, { ...settings, marginLeft: 100 })).toContain('w:left="0"')
    expect(applySectionSettings(sectPr, { ...atTop, marginTop: 100 })).toContain('w:top="0"')
    expect(applySectionSettings(sectPr, { ...settings, marginTopFixed: false })).toContain(
      'w:top="1530"',
    )
  })

  it('single-quoted page attributes are read, not silently defaulted', () => {
    // XML permits ' as the attribute delimiter; the old pattern only matched "
    // and quietly substituted the 1-inch US Letter defaults for the real page
    const sectPr =
      "<w:sectPr><w:pgSz w:w='11906' w:h='16838'/>" +
      "<w:pgMar w:top='720' w:right='900' w:bottom='1080' w:left='1440' w:header='360' w:footer='360' w:gutter='0'/>" +
      "<w:cols w:num='2' w:space='240'/></w:sectPr>"
    expect(sectionSettingsFromXml(sectPr)).toMatchObject({
      pageWidth: 11906,
      pageHeight: 16838,
      marginTop: 720,
      marginRight: 900,
      marginBottom: 1080,
      marginLeft: 1440,
      headerDist: 360,
      footerDist: 360,
      columns: 2,
      colSpace: 240,
    })
  })

  it('a section-break paragraph with visible text stays an editable paragraph (tdf#159032)', async () => {
    const withText =
      '<w:p><w:pPr><w:spacing w:after="0"/><w:sectPr>' +
      '<w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr>' +
      '<w:r><w:t>section one tail</w:t></w:r></w:p>'
    const source = await buildDocx({ bodyXml: P('a') + withText + P('b') })
    const parsed = await parseDocx(source)
    const blk = parsed.blocks[1]
    expect(blk.type).toBe('paragraph')
    expect(blk.runs).toEqual([{ text: 'section one tail' }])
    expect(blk.rawPPr).toContain('<w:sectPr')
    // section boundary still closes at this block
    const sections = readSections(parsed)
    expect(sections.length).toBe(2)
    expect(sections[0].lastBlockIndex).toBe(1)

    // unedited: byte-identical
    const visible = parsed.blocks.filter((b) => !b.hidden).map((b) => b.docxIndex!)
    const asIs: SaveBlock[] = visible.map((docxIndex) => ({ kind: 'original', docxIndex }))
    expect(await saveDocx(parsed, asIs)).toBe(source)

    // edited text: the sectPr must survive regeneration
    const edited: SaveBlock[] = visible.map((docxIndex) =>
      docxIndex === blk.docxIndex
        ? {
            kind: 'generated',
            block: {
              type: 'paragraph',
              rawPPr: blk.rawPPr,
              runs: [{ text: 'edited tail' }],
            },
          }
        : { kind: 'original', docxIndex },
    )
    const saved = await saveDocx(parsed, edited)
    const reparsed = await parseDocx(saved)
    expect(readSections(reparsed).length).toBe(2)
    expect(JSON.stringify(reparsed.blocks)).toContain('edited tail')
  })

  it('parses startType/titlePg/pgNumType/header-footer references per section', async () => {
    const extra =
      '<w:headerReference w:type="default" r:id="rId7"/>' +
      '<w:footerReference w:type="first" r:id="rId8"/>' +
      '<w:titlePg/><w:pgNumType w:start="5"/>'
    const bodyXml = P('a') + sectBreakPara({ continuous: true, extra }) + P('b')
    const parsed = await parseDocx(await buildDocx({ bodyXml }))
    const sections = readSections(parsed)
    expect(sections[0].startType).toBe('continuous')
    expect(sections[0].titlePg).toBe(true)
    expect(sections[0].pageNumberStart).toBe(5)
    expect(sections[0].headerRefs.default).toBe('rId7')
    expect(sections[0].footerRefs.first).toBe('rId8')
    expect(sections[1].startType).toBe('nextPage')
    expect(sections[1].titlePg).toBe(false)
    expect(sections[1].pageNumberStart).toBeUndefined()
  })

  it('three sections with mixed portrait/landscape', async () => {
    const bodyXml =
      P('纵向一') + sectBreakPara() + P('横向二') + sectBreakPara({ landscape: true }) + P('纵向三')
    const parsed = await parseDocx(await buildDocx({ bodyXml }))
    const sections = readSections(parsed)
    expect(sections.map((s) => s.settings.orientation)).toEqual([
      'portrait',
      'landscape',
      'portrait',
    ])
    expect(sections.map((s) => s.firstBlockIndex)).toEqual([0, 2, 4])
  })

  it('hfParts: parses all header/footer parts by rId (PAGE field displayed as PAGE_MARK)', async () => {
    const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    const headerXml = `${XML}<w:hdr ${W}><w:p><w:r><w:t>第一节页眉</w:t></w:r></w:p></w:hdr>`
    const footerXml =
      `${XML}<w:ftr ${W}><w:p><w:r><w:t>第 </w:t></w:r>` +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t> 页</w:t></w:r></w:p></w:ftr>'
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const bytes = await buildDocx({
      bodyXml:
        P('a') +
        sectBreakPara({
          extra:
            '<w:headerReference w:type="default" r:id="rId20"/><w:footerReference w:type="default" r:id="rId21"/>',
        }) +
        P('b'),
      extraRels:
        `<Relationship Id="rId20" Type="${REL}/header" Target="header1.xml"/>` +
        `<Relationship Id="rId21" Type="${REL}/footer" Target="footer1.xml"/>`,
      extraParts: [
        {
          path: 'word/header1.xml',
          xml: headerXml,
          contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
        },
        {
          path: 'word/footer1.xml',
          xml: footerXml,
          contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml',
        },
      ],
    })
    const parsed = await parseDocx(bytes)
    expect(parsed.hfParts?.rId20?.text).toBe('第一节页眉')
    expect(parsed.hfParts?.rId21?.hasPageNumber).toBe(true)
    expect(parsed.hfParts?.rId21?.text).toContain(PAGE_MARK)
    const sections = readSections(parsed)
    expect(sections[0].headerRefs.default).toBe('rId20')
    expect(sections[0].footerRefs.default).toBe('rId21')
    expect(sections[1].headerRefs.default).toBeUndefined()
  })

  it('applySectionStartType: inserts/replaces/removes w:type', () => {
    const base = '<w:sectPr><w:pgSz w:w="1" w:h="2"/></w:sectPr>'
    expect(applySectionStartType(base, 'continuous')).toBe(
      '<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="1" w:h="2"/></w:sectPr>',
    )
    const cont = '<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="1" w:h="2"/></w:sectPr>'
    expect(applySectionStartType(cont, 'evenPage')).toContain('<w:type w:val="evenPage"/>')
    expect(applySectionStartType(cont, 'nextPage')).toBe(base)
    // Without pgSz, insert at the start of sectPr
    expect(applySectionStartType('<w:sectPr></w:sectPr>', 'oddPage')).toBe(
      '<w:sectPr><w:type w:val="oddPage"/></w:sectPr>',
    )
  })

  it('self-closing w:sectPr is expanded so a rewritten child lands inside it', async () => {
    // The open-tag anchor also matched <w:sectPr/> whole, so the new child was
    // written after the element: a sibling of w:sectPr, not a CT_SectPr child.
    const settings = sectionSettingsFromXml(
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>',
    )
    const rewritten = applySectionSettings('<w:sectPr/>', settings)
    expect(rewritten).toBe(
      '<w:sectPr>' +
        '<w:pgSz w:w="11906" w:h="16838"/>' +
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>' +
        '</w:sectPr>',
    )
    expect(applySectionStartType('<w:sectPr/>', 'continuous')).toBe(
      '<w:sectPr><w:type w:val="continuous"/></w:sectPr>',
    )

    // same anchor on the save path, for the per-section reference injection
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: P('a') + '<w:p><w:pPr><w:sectPr/></w:pPr></w:p>' + P('b') }),
    )
    const sections = readSections(parsed)
    const visible: SaveBlock[] = parsed.blocks
      .filter((b) => !b.hidden && b.docxIndex !== null)
      .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))
    const saved = await saveDocx(parsed, visible, {
      sectionHf: [
        {
          lastBlockIndex: sections[0].lastBlockIndex,
          kind: 'header',
          hf: { text: '\u7b2c\u4e00\u8282\u9875\u7709' },
        },
      ],
    })
    const zip = await (await import('jszip')).default.loadAsync(saved)
    const docXml = await zip.file('word/document.xml')!.async('string')
    expect(docXml).toMatch(/<w:pPr><w:sectPr><w:headerReference w:type="default"/)
    expect(docXml).not.toContain('<w:sectPr/>')
  })

  it('section edit round-trip: non-final sectPr rewritten via kind:xml, final section via options.section', async () => {
    const bytes = await buildDocx({
      bodyXml: P('第一节') + sectBreakPara({ landscape: true }) + P('第二节'),
    })
    const parsed = await parseDocx(bytes)
    const sections = readSections(parsed)
    // Section 1: landscape → change to portrait narrow margins (simulating layout applied
    // to the section under the cursor)
    const edited = {
      ...sections[0].settings,
      orientation: 'portrait' as const,
      pageWidth: sections[0].settings.pageHeight,
      pageHeight: sections[0].settings.pageWidth,
      marginTop: 567,
    }
    const breakBlock = parsed.blocks.find((b) => b.docxIndex === sections[0].lastBlockIndex)!
    const newXml = breakBlock.originalXml!.replace(
      sections[0].sectPrXml,
      applySectionStartType(applySectionSettings(sections[0].sectPrXml, edited), 'continuous'),
    )
    const finalBlocks: SaveBlock[] = parsed.blocks
      .filter((b) => !b.hidden)
      .map((b) =>
        b.docxIndex === sections[0].lastBlockIndex
          ? { kind: 'xml', xml: newXml }
          : { kind: 'original', docxIndex: b.docxIndex! },
      )
    const saved = await saveDocx(parsed, finalBlocks, {
      section: { ...sections[1].settings, marginLeft: 999 },
    })
    const reparsed = readSections(await parseDocx(saved))
    expect(reparsed[0].settings.orientation).toBe('portrait')
    expect(reparsed[0].settings.marginTop).toBe(567)
    expect(reparsed[0].startType).toBe('continuous')
    expect(reparsed[1].settings.marginLeft).toBe(999)
  })

  it('insert section break: new break paragraph via kind:xml + trailing sectPr gets w:type', async () => {
    const bytes = await buildDocx({ bodyXml: P('a') + P('b') })
    const parsed = await parseDocx(bytes)
    const sections = readSections(parsed)
    expect(sections.length).toBe(1)
    const breakXml = `<w:p><w:pPr>${'<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'}</w:pPr></w:p>`
    const visible = parsed.blocks.filter((b) => !b.hidden)
    const finalBlocks: SaveBlock[] = [
      { kind: 'original', docxIndex: visible[0].docxIndex! },
      { kind: 'xml', xml: breakXml },
      { kind: 'original', docxIndex: visible[1].docxIndex! },
    ]
    const saved = await saveDocx(parsed, finalBlocks, { sectionStartType: 'continuous' })
    const reparsed = readSections(await parseDocx(saved))
    expect(reparsed.length).toBe(2)
    expect(reparsed[0].lastBlockIndex).toBe(1)
    expect(reparsed[1].startType).toBe('continuous')
    expect(reparsed[1].firstBlockIndex).toBe(2)
  })

  it('a body without a w:sectPr gets one when the last section is edited', async () => {
    const bytes = await buildDocx({ bodyXml: P('a') + P('b'), sectPrXml: '' })
    const parsed = await parseDocx(bytes)
    const [only] = readSections(parsed)
    expect(only.sectPrXml).toBe('')
    const visible = parsed.blocks.filter((b) => !b.hidden)
    const asIs: SaveBlock[] = visible.map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))
    expect(await saveDocx(parsed, asIs)).toBe(bytes)

    const twoColumns = applySectionSettings(defaultSectPrXml(only.settings), {
      ...only.settings,
      columns: 2,
    })
    const broken: SaveBlock[] = [
      asIs[0],
      { kind: 'xml', xml: `<w:p><w:pPr>${twoColumns}</w:pPr></w:p>` },
      asIs[1],
    ]
    const saved = await saveDocx(parsed, broken, { sectionStartType: 'continuous' })
    const reparsed = readSections(await parseDocx(saved))
    expect(reparsed.length).toBe(2)
    expect(reparsed[0].settings.columns).toBe(2)
    expect(reparsed[1].startType).toBe('continuous')
    expect(reparsed[1].settings).toEqual(only.settings)

    const edited = await saveDocx(parsed, asIs, { section: { ...only.settings, marginLeft: 999 } })
    expect(readSections(await parseDocx(edited))[0].settings.marginLeft).toBe(999)
  })

  it('unedited multi-section document saves byte-identical', async () => {
    const bytes = await buildDocx({
      bodyXml: P('第一节') + sectBreakPara({ landscape: true }) + P('第二节'),
    })
    const parsed = await parseDocx(bytes)
    readSections(parsed)
    const visible: SaveBlock[] = parsed.blocks
      .filter((b) => !b.hidden)
      .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))
    expect(await saveDocx(parsed, visible)).toBe(bytes)
  })
})

describe('sectionHf per-section headers/footers', () => {
  const visibleBlocks = (parsed: Awaited<ReturnType<typeof parseDocx>>): SaveBlock[] =>
    parsed.blocks
      .filter((b) => !b.hidden && b.docxIndex !== null)
      .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))

  it('section without references: new part + reference injected into that sectPr, neighbors unaffected', async () => {
    const bodyXml = P('第一节') + sectBreakPara() + P('第二节')
    const parsed = await parseDocx(await buildDocx({ bodyXml }))
    const sections = readSections(parsed)
    expect(sections[0].headerRefs.default).toBeUndefined()

    const saved = await saveDocx(parsed, visibleBlocks(parsed), {
      sectionHf: [
        {
          lastBlockIndex: sections[0].lastBlockIndex,
          kind: 'header',
          hf: { text: '\u7b2c\u4e00\u8282\u9875\u7709' },
        },
      ],
    })
    const reparsed = await parseDocx(saved)
    const secs = readSections(reparsed)
    const rId = secs[0].headerRefs.default
    expect(rId).toBeDefined()
    expect(reparsed.hfParts?.[rId!]?.text).toContain('第一节页眉')
    // The last section did not get a reference stuffed in
    expect(secs[1].headerRefs.default).toBeUndefined()
    // The reference is the first child of that section's sectPr
    const zip = await (await import('jszip')).default.loadAsync(saved)
    const docXml = await zip.file('word/document.xml')!.async('string')
    expect(docXml).toMatch(/<w:sectPr[^>]*><w:headerReference w:type="default"/)
  })

  it('section with an existing reference: rewrites the referenced part instead of creating one', async () => {
    const HDR =
      '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:p><w:r><w:t>旧页眉</w:t></w:r></w:p></w:hdr>'
    const bodyXml =
      P('第一节') +
      sectBreakPara({ extra: '<w:headerReference w:type="default" r:id="rId60"/>' }) +
      P('第二节')
    const bytes = await buildDocx({
      bodyXml,
      extraRels:
        '<Relationship Id="rId60" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
      extraParts: [
        {
          path: 'word/header1.xml',
          xml: HDR,
          contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
        },
      ],
    })
    const parsed = await parseDocx(bytes)
    const sections = readSections(parsed)
    expect(sections[0].headerRefs.default).toBe('rId60')

    const saved = await saveDocx(parsed, visibleBlocks(parsed), {
      sectionHf: [
        { lastBlockIndex: sections[0].lastBlockIndex, kind: 'header', hf: { text: '新页眉' } },
      ],
    })
    const zip = await (await import('jszip')).default.loadAsync(saved)
    const hdr = await zip.file('word/header1.xml')!.async('string')
    expect(hdr).toContain('新页眉')
    expect(zip.file('word/header2.xml')).toBeNull()
    // Reference count unchanged (no duplicate injection)
    const docXml = await zip.file('word/document.xml')!.async('string')
    expect(docXml.match(/<w:headerReference/g)).toHaveLength(1)
  })

  it('section with a paired reference: rewrites that part, injects no duplicate', async () => {
    // the loop matched only the self-closing double-quoted form, so this
    // reference read as absent and a second footerReference was written
    const FTR =
      '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:p><w:r><w:t>\u65e7\u9875\u811a</w:t></w:r></w:p></w:ftr>'
    const bytes = await buildDocx({
      bodyXml:
        P('\u7b2c\u4e00\u8282') +
        sectBreakPara({
          extra: '<w:footerReference w:type="default" r:id="rId61"></w:footerReference>',
        }) +
        P('\u7b2c\u4e8c\u8282'),
      extraRels:
        '<Relationship Id="rId61" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>',
      extraParts: [
        {
          path: 'word/footer1.xml',
          xml: FTR,
          contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml',
        },
      ],
    })
    const parsed = await parseDocx(bytes)
    const sections = readSections(parsed)
    expect(sections[0].footerRefs.default).toBe('rId61')

    const saved = await saveDocx(parsed, visibleBlocks(parsed), {
      sectionHf: [
        {
          lastBlockIndex: sections[0].lastBlockIndex,
          kind: 'footer',
          hf: { text: '\u65b0\u9875\u811a' },
        },
      ],
    })
    const zip = await (await import('jszip')).default.loadAsync(saved)
    expect(await zip.file('word/footer1.xml')!.async('string')).toContain('\u65b0\u9875\u811a')
    expect(zip.file('word/footer2.xml')).toBeNull()
    const docXml = await zip.file('word/document.xml')!.async('string')
    expect(docXml.match(/<w:footerReference/g)).toHaveLength(1)
  })

  it('kind:xml section-break block (layout rewritten in the same pass) can also receive references', async () => {
    const bodyXml = P('第一节') + sectBreakPara({ landscape: true }) + P('第二节')
    const parsed = await parseDocx(await buildDocx({ bodyXml }))
    const sections = readSections(parsed)
    const breakBlock = parsed.blocks.find((b) => b.docxIndex === sections[0].lastBlockIndex)!
    const rewritten = applySectionSettings(sections[0].sectPrXml, {
      ...sections[0].settings,
      marginTop: 720,
    })
    const finalBlocks: SaveBlock[] = parsed.blocks
      .filter((b) => !b.hidden && b.docxIndex !== null)
      .map((b) =>
        b.docxIndex === sections[0].lastBlockIndex
          ? {
              kind: 'xml' as const,
              xml: breakBlock.originalXml!.replace(sections[0].sectPrXml, rewritten),
              docxIndex: b.docxIndex!,
            }
          : { kind: 'original' as const, docxIndex: b.docxIndex! },
      )
    const saved = await saveDocx(parsed, finalBlocks, {
      sectionHf: [
        { lastBlockIndex: sections[0].lastBlockIndex, kind: 'footer', hf: { text: '第一节页脚' } },
      ],
    })
    const reparsed = await parseDocx(saved)
    const secs = readSections(reparsed)
    expect(secs[0].settings.marginTop).toBe(720)
    const rId = secs[0].footerRefs.default
    expect(rId).toBeDefined()
    expect(reparsed.hfParts?.[rId!]?.text).toContain('第一节页脚')
  })
})

describe('sectionHfUnlink (Link to Previous switched on)', () => {
  const HDR = (text: string) =>
    '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    `<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:hdr>`
  const headerRel = (rId: string, file: string) =>
    `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="${file}"/>`
  const part = (path: string, xml: string) => ({
    path,
    xml,
    contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
  })
  const visibleBlocks = (parsed: Awaited<ReturnType<typeof parseDocx>>): SaveBlock[] =>
    parsed.blocks
      .filter((b) => !b.hidden && b.docxIndex !== null)
      .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))

  it('removes a break-paragraph section reference so the section inherits again', async () => {
    const bodyXml =
      P('one') +
      sectBreakPara({ extra: '<w:headerReference w:type="default" r:id="rId60"/>' }) +
      P('two') +
      sectBreakPara({ extra: '<w:headerReference w:type="default" r:id="rId61"/>' }) +
      P('three')
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml,
        extraRels: headerRel('rId60', 'header1.xml') + headerRel('rId61', 'header2.xml'),
        extraParts: [
          part('word/header1.xml', HDR('first')),
          part('word/header2.xml', HDR('second')),
        ],
      }),
    )
    const sections = readSections(parsed)
    expect(sections[1].headerRefs.default).toBe('rId61')
    const saved = await saveDocx(parsed, visibleBlocks(parsed), {
      sectionHfUnlink: [{ lastBlockIndex: sections[1].lastBlockIndex, kind: 'header' }],
    })
    const secs = readSections(await parseDocx(saved))
    expect(secs[0].headerRefs.default).toBe('rId60')
    expect(secs[1].headerRefs.default).toBeUndefined()
    expect(secs[2].headerRefs.default).toBeUndefined()
  })

  it('removes the trailing sectPr reference and leaves first/even variants alone', async () => {
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          P('one') +
          sectBreakPara({ extra: '<w:headerReference w:type="default" r:id="rId60"/>' }) +
          P('two'),
        sectPrExtra:
          '<w:headerReference w:type="default" r:id="rId61"/><w:headerReference w:type="first" r:id="rId62"/>',
        extraRels:
          headerRel('rId60', 'header1.xml') +
          headerRel('rId61', 'header2.xml') +
          headerRel('rId62', 'header3.xml'),
        extraParts: [
          part('word/header1.xml', HDR('first')),
          part('word/header2.xml', HDR('last')),
          part('word/header3.xml', HDR('title')),
        ],
      }),
    )
    const sections = readSections(parsed)
    const last = sections[sections.length - 1]
    expect(last.headerRefs.default).toBe('rId61')
    const saved = await saveDocx(parsed, visibleBlocks(parsed), {
      sectionHfUnlink: [{ lastBlockIndex: last.lastBlockIndex, kind: 'header' }],
    })
    const secs = readSections(await parseDocx(saved))
    expect(secs[1].headerRefs.default).toBeUndefined()
    expect(secs[1].headerRefs.first).toBe('rId62')
    expect(secs[0].headerRefs.default).toBe('rId60')
  })
})

describe('sectionHf / sectionHfUnlink with first-page variants', () => {
  const visibleBlocks = (parsed: Awaited<ReturnType<typeof parseDocx>>): SaveBlock[] =>
    parsed.blocks
      .filter((b) => !b.hidden && b.docxIndex !== null)
      .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))

  it('a first-page edit on a non-final section creates a w:type="first" reference of its own', async () => {
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: P('one') + sectBreakPara() + P('two') }),
    )
    const sections = readSections(parsed)
    const saved = await saveDocx(parsed, visibleBlocks(parsed), {
      sectionHf: [
        {
          lastBlockIndex: sections[0].lastBlockIndex,
          kind: 'header',
          variant: 'first',
          hf: { text: 'title page' },
        },
      ],
    })
    const reparsed = await parseDocx(saved)
    const secs = readSections(reparsed)
    expect(secs[0].headerRefs.first).toBeDefined()
    expect(secs[0].headerRefs.default).toBeUndefined()
    expect(reparsed.hfParts?.[secs[0].headerRefs.first!]?.text).toContain('title page')
  })

  it('unlinking the first-page variant leaves the default reference in place', async () => {
    const HDR = (t: string) =>
      '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      `<w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:hdr>`
    const rel = (rId: string, file: string) =>
      `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="${file}"/>`
    const ct = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml'
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          P('one') +
          sectBreakPara({
            extra:
              '<w:headerReference w:type="default" r:id="rId60"/><w:headerReference w:type="first" r:id="rId61"/>',
          }) +
          P('two'),
        extraRels: rel('rId60', 'header1.xml') + rel('rId61', 'header2.xml'),
        extraParts: [
          { path: 'word/header1.xml', xml: HDR('default'), contentType: ct },
          { path: 'word/header2.xml', xml: HDR('first'), contentType: ct },
        ],
      }),
    )
    const sections = readSections(parsed)
    const saved = await saveDocx(parsed, visibleBlocks(parsed), {
      sectionHfUnlink: [
        { lastBlockIndex: sections[0].lastBlockIndex, kind: 'header', variant: 'first' },
      ],
    })
    const secs = readSections(await parseDocx(saved))
    expect(secs[0].headerRefs.first).toBeUndefined()
    expect(secs[0].headerRefs.default).toBe('rId60')
  })
})

describe('column widths + section bidi (P3 pdf2docx support)', () => {
  const BASE =
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'

  it('colWidths emits explicit unequal w:col children', async () => {
    const { sectionSettingsFromXml } = await import('../src/index')
    const base = sectionSettingsFromXml(BASE)
    const xml = applySectionSettings(BASE, {
      ...base,
      columns: 2,
      colSpace: 400,
      colWidths: [3000, 6000],
    })
    expect(xml).toContain(
      '<w:cols w:num="2" w:space="400" w:equalWidth="0"><w:col w:w="3000" w:space="400"/><w:col w:w="6000"/></w:cols>',
    )
  })

  it('parse reads colWidths and bidi back; re-applying identical values is byte-stable', async () => {
    const { sectionSettingsFromXml } = await import('../src/index')
    const base = sectionSettingsFromXml(BASE)
    const once = applySectionSettings(BASE, {
      ...base,
      columns: 2,
      colSpace: 400,
      colWidths: [3000, 6000],
      bidi: true,
    })
    expect(once).toContain('<w:bidi/>')
    const parsed = sectionSettingsFromXml(once)
    expect(parsed.columns).toBe(2)
    expect(parsed.colWidths).toEqual([3000, 6000])
    expect(parsed.bidi).toBe(true)
    // round-trip: parse → apply must not rewrite the element
    expect(applySectionSettings(once, parsed)).toBe(once)
  })

  it('the line between columns is read, written on either spelling of w:cols and removed', async () => {
    const { sectionSettingsFromXml } = await import('../src/index')
    const two = BASE.replace('</w:sectPr>', '<w:cols w:num="2" w:space="720"/></w:sectPr>')
    const base = sectionSettingsFromXml(two)
    expect(base.colSep).toBeUndefined()
    const ruled = applySectionSettings(two, { ...base, colSep: true })
    expect(ruled).toContain('<w:cols w:num="2" w:space="720" w:sep="1"/>')
    expect(sectionSettingsFromXml(ruled).colSep).toBe(true)
    expect(applySectionSettings(ruled, sectionSettingsFromXml(ruled))).toBe(ruled)
    expect(applySectionSettings(ruled, { ...base, colSep: false })).toBe(two)
    // a section given columns and the line in one edit
    const fresh = applySectionSettings(BASE, {
      ...sectionSettingsFromXml(BASE),
      columns: 3,
      colSep: true,
    })
    expect(fresh).toMatch(/<w:cols w:num="3" w:space="\d+" w:sep="1"\/><\/w:sectPr>/)
    const unequal = applySectionSettings(two, { ...base, colWidths: [3000, 5306], colSep: true })
    expect(unequal).toContain(
      '<w:cols w:num="2" w:space="720" w:equalWidth="0" w:sep="1"><w:col w:w="3000" w:space="720"/><w:col w:w="5306"/></w:cols>',
    )
    expect(sectionSettingsFromXml(unequal)).toMatchObject({
      colSep: true,
      colEqualWidth: false,
      colWidths: [3000, 5306],
    })
    expect(sectionSettingsFromXml(two.replace('w:space="720"', "w:sep='true'")).colSep).toBe(true)
    expect(sectionSettingsFromXml(two.replace('w:space="720"', 'w:sep="0"')).colSep).toBeUndefined()
  })

  it('equal columns asked for on an unequal section drop the width list', async () => {
    const { sectionSettingsFromXml } = await import('../src/index')
    const unequal = BASE.replace(
      '</w:sectPr>',
      '<w:cols w:num="2" w:space="400" w:equalWidth="0" w:sep="1"><w:col w:w="3000" w:space="400"/><w:col w:w="5626"/></w:cols><w:docGrid w:linePitch="360"/></w:sectPr>',
    )
    const parsed = sectionSettingsFromXml(unequal)
    expect(parsed.colEqualWidth).toBe(false)
    const { colWidths: _widths, ...rest } = parsed
    const equal = applySectionSettings(unequal, { ...rest, colEqualWidth: true })
    expect(equal).toContain('<w:cols w:num="2" w:space="400" w:sep="1"/><w:docGrid')
    const read = sectionSettingsFromXml(equal)
    expect(read.colEqualWidth).toBeUndefined()
    expect(read.colWidths).toBeUndefined()
    // a changed count keeps no claim of unequal widths without a list
    const three = applySectionSettings(unequal, { ...parsed, columns: 3 })
    expect(three).toContain('<w:cols w:num="3" w:space="400" w:sep="1"/>')
  })

  it('colWidths is read back from w:col written as an empty element pair', async () => {
    const { sectionSettingsFromXml } = await import('../src/index')
    // the old pattern required the self-closing spelling, so a paired w:col left
    // colWidths undefined and the unequal widths were lost on the next save
    const paired =
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:cols w:num="3" w:space="425" w:equalWidth="0">' +
      '<w:col w:w="2000"></w:col><w:col w:w="3000" w:space="425"/>' +
      '<w:col w:w="4390"></w:col></w:cols></w:sectPr>'
    const parsed = sectionSettingsFromXml(paired)
    expect(parsed.columns).toBe(3)
    expect(parsed.colWidths).toEqual([2000, 3000, 4390])
    // the writer reads the current widths with the same pattern, so a paired
    // w:cols element round-trips untouched instead of being rebuilt
    const cols = /<w:cols[\s\S]*?<\/w:cols>/.exec(paired)![0]
    expect(applySectionSettings(paired, parsed)).toContain(cols)
  })

  it('vAlign and bidi are read from the empty element pair spelling', async () => {
    const { sectionSettingsFromXml } = await import('../src/index')
    // both flags were matched self-closing only, so a paired spelling was read as
    // "not set": the page lost its vertical alignment and an RTL section came back LTR
    const paired =
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:bidi></w:bidi><w:vAlign w:val="center"></w:vAlign></w:sectPr>'
    expect(sectionSettingsFromXml(paired)).toMatchObject({ vAlign: 'center', bidi: true })
    // the self-closing spelling still reads, and w:bidiVisual is not w:bidi
    const selfClosing =
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:bidiVisual/><w:vAlign w:val="both"/></w:sectPr>'
    expect(sectionSettingsFromXml(selfClosing)).toMatchObject({ vAlign: 'both' })
    expect(sectionSettingsFromXml(selfClosing).bidi).toBeUndefined()
  })

  it('undefined bidi leaves an existing w:bidi untouched; false removes it', async () => {
    const { sectionSettingsFromXml } = await import('../src/index')
    const withBidi = BASE.replace('</w:sectPr>', '<w:bidi/></w:sectPr>')
    const base = sectionSettingsFromXml(BASE)
    const kept = applySectionSettings(withBidi, { ...base, bidi: undefined })
    expect(kept).toContain('<w:bidi/>')
    const removed = applySectionSettings(withBidi, { ...base, bidi: false })
    expect(removed).not.toContain('<w:bidi/>')
  })

  it('bidi: true over an explicit w:val="0" turns the section RTL', async () => {
    const { sectionSettingsFromXml } = await import('../src/index')
    const off = BASE.replace('</w:sectPr>', '<w:bidi w:val="0"/></w:sectPr>')
    const base = sectionSettingsFromXml(BASE)
    const out = applySectionSettings(off, { ...base, bidi: true })
    expect(out.match(/<w:bidi/g)).toHaveLength(1)
    expect(sectionSettingsFromXml(out).bidi).toBe(true)
  })

  it('NewImage posOffsetEmu positions a floating image numerically', async () => {
    const parsed = await parseDocx(await buildDocx({ bodyXml: P('文字') }))
    const blocks: SaveBlock[] = [
      ...parsed.blocks
        .filter((b) => !b.hidden && b.docxIndex !== null)
        .map((b) => ({ kind: 'original' as const, docxIndex: b.docxIndex! })),
      {
        kind: 'image',
        image: {
          base64:
            'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
          mime: 'image/png',
          widthPx: 100,
          heightPx: 80,
          wrap: 'square-right',
          posOffsetEmu: { x: 4165600, y: 0 },
        },
      },
    ]
    const saved = await saveDocx(parsed, blocks, {})
    const reparsed = await parseDocx(saved)
    const xml = reparsed.internal.documentXml
    expect(xml).toContain('<wp:anchor')
    expect(xml).toContain('<wp:posOffset>4165600</wp:posOffset>')
    expect(xml).toContain('<wp:wrapSquare')
  })
})

describe('pgNumType page numbering', () => {
  it('applyPageNumType inserts/replaces/removes', async () => {
    const { applyPageNumType } = await import('../src/index')
    const base =
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/><w:cols w:space="425"/></w:sectPr>'
    const withFmt = applyPageNumType(base, 'lowerRoman', 3)
    expect(withFmt).toContain('<w:pgNumType w:fmt="lowerRoman" w:start="3"/><w:cols')
    // Replacement does not duplicate
    const replaced = applyPageNumType(withFmt, 'upperLetter', undefined)
    expect(replaced.match(/<w:pgNumType/g)).toHaveLength(1)
    expect(replaced).toContain('w:fmt="upperLetter"')
    expect(replaced).not.toContain('w:start=')
    // All-unset removes the tag
    expect(applyPageNumType(withFmt, undefined, undefined)).not.toContain('pgNumType')
    // Without cols it lands right before </w:sectPr>
    const noCols = base.replace('<w:cols w:space="425"/>', '')
    expect(applyPageNumType(noCols, 'decimal', undefined)).toContain(
      '<w:pgNumType w:fmt="decimal"/></w:sectPr>',
    )
  })

  it('applyPageNumType keeps the chapter numbering it does not edit', async () => {
    const { applyPageNumType } = await import('../src/index')
    const base =
      '<w:sectPr><w:pgNumType w:fmt="decimal" w:start="1" w:chapStyle="1" w:chapSep="emDash"/><w:cols w:space="425"/></w:sectPr>'
    expect(applyPageNumType(base, 'upperRoman', undefined)).toContain(
      '<w:pgNumType w:fmt="upperRoman" w:chapStyle="1" w:chapSep="emDash"/><w:cols',
    )
    expect(applyPageNumType(base, undefined, undefined)).toContain(
      '<w:pgNumType w:chapStyle="1" w:chapSep="emDash"/>',
    )
  })

  it('applyPageNumType sets, changes and takes off the chapter number', async () => {
    const { applyPageNumType, sectionFromSectPr } = await import('../src/index')
    const base = '<w:sectPr><w:pgNumType w:fmt="decimal"/><w:cols w:space="425"/></w:sectPr>'
    const set = applyPageNumType(base, 'decimal', undefined, { style: 2, sep: 'colon' })
    expect(set).toContain('<w:pgNumType w:fmt="decimal" w:chapStyle="2" w:chapSep="colon"/><w:cols')
    expect(sectionFromSectPr(set, 0, 0).pageNumberChapter).toEqual({ style: 2, sep: 'colon' })
    // the hyphen is the default separator and is not written
    const hyphen = applyPageNumType(set, undefined, undefined, { style: 1, sep: 'hyphen' })
    expect(hyphen).toContain('<w:pgNumType w:chapStyle="1"/>')
    expect(sectionFromSectPr(hyphen, 0, 0).pageNumberChapter).toEqual({ style: 1, sep: 'hyphen' })
    const off = applyPageNumType(set, 'decimal', undefined, null)
    expect(off).toContain('<w:pgNumType w:fmt="decimal"/>')
    expect(sectionFromSectPr(off, 0, 0).pageNumberChapter).toBeUndefined()
    expect(applyPageNumType(set, undefined, undefined, null)).not.toContain('pgNumType')
  })

  it('SaveOptions.pgNumType writes the final section and round-trips', async () => {
    const parsed = await parseDocx(await buildDocx({ bodyXml: P('正文') }))
    const blocks: SaveBlock[] = parsed.blocks
      .filter((b) => !b.hidden && b.docxIndex !== null)
      .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))
    const saved = await saveDocx(parsed, blocks, { pgNumType: { fmt: 'upperRoman', start: 5 } })
    const secs = readSections(await parseDocx(saved))
    expect(secs[0].pageNumberFmt).toBe('upperRoman')
    expect(secs[0].pageNumberStart).toBe(5)
  })
})

describe('sectPr tags written as empty element pairs', () => {
  it('applyPageNumType / applySectionStartType / applyTitlePg replace the pair, never both', async () => {
    const { applyPageNumType, applyTitlePg } = await import('../src/index')
    // <w:pgNumType ...></w:pgNumType> is as valid as the self-closing spelling; the
    // strip only understood the latter, so the rewrite left the old copy in place and
    // wrote the tag a second time into the same sectPr
    const base =
      '<w:sectPr><w:type w:val="continuous"></w:type>' +
      '<w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgNumType w:fmt="lowerRoman" w:start="3"></w:pgNumType>' +
      '<w:cols w:space="425"/><w:titlePg></w:titlePg></w:sectPr>'

    const numbered = applyPageNumType(base, 'upperRoman', 5)
    expect(numbered.match(/<w:pgNumType/g)).toHaveLength(1)
    expect(numbered).toContain('<w:pgNumType w:fmt="upperRoman" w:start="5"/><w:cols')
    const started = applySectionStartType(base, 'oddPage')
    expect(started.match(/<w:type/g)).toHaveLength(1)
    expect(started).toContain('<w:type w:val="oddPage"/><w:pgSz')
    const titled = applyTitlePg(base, true)
    expect(titled.match(/<w:titlePg/g)).toHaveLength(1)
    expect(titled).toContain('<w:titlePg/>')

    // the removal paths take the pair with them
    expect(applyPageNumType(base, undefined, undefined)).not.toContain('pgNumType')
    expect(applySectionStartType(base, 'nextPage')).not.toContain('<w:type')
    expect(applyTitlePg(base, false)).not.toContain('titlePg')
  })

  it('section bidi round-trips a paired element once and honours an explicit w:val', async () => {
    const { applySectionSettings, sectionSettingsFromXml } = await import('../src/index')
    const base =
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>' +
      '<w:cols w:space="425"/></w:sectPr>'

    // the reader learned the pair but the writer still probed for <w:bidi/>, so
    // re-applying parsed settings wrote a second w:bidi into the same sectPr
    const paired = base.replace('</w:sectPr>', '<w:bidi></w:bidi></w:sectPr>')
    const once = applySectionSettings(paired, { ...sectionSettingsFromXml(paired), bidi: true })
    expect(once.match(/<w:bidi/g)).toHaveLength(1)
    // and the off path has to take the pair with it, not only a self-closing tag
    const off = applySectionSettings(paired, { ...sectionSettingsFromXml(paired), bidi: false })
    expect(off).not.toContain('bidi')

    // ST_OnOff: an explicit off value is off, whichever quote style wrote it
    for (const tag of ['<w:bidi w:val="0"/>', "<w:bidi w:val='0'/>", '<w:bidi w:val="false"/>']) {
      expect(
        sectionSettingsFromXml(base.replace('</w:sectPr>', tag + '</w:sectPr>')).bidi,
      ).toBeUndefined()
    }
    expect(
      sectionSettingsFromXml(base.replace('</w:sectPr>', '<w:bidi w:val="1"/></w:sectPr>')).bidi,
    ).toBe(true)

    // w:vAlign is read off its start tag, so it follows the same quote rule
    expect(
      sectionSettingsFromXml(base.replace('</w:sectPr>', "<w:vAlign w:val='bottom'/></w:sectPr>")),
    ).toMatchObject({ vAlign: 'bottom' })
  })
})

describe('SaveOptions.numbering write-back', () => {
  const P2 = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
  const LI = (numId: number, text: string) =>
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
  const NUMBERING =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:abstractNum w:abstractNumId="3"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
    '<w:num w:numId="5"><w:abstractNumId w:val="3"/></w:num>' +
    '</w:numbering>'

  it('restartNums: appends a w:num pointing at an existing abstractNum + startOverride', async () => {
    const bytes = await buildDocx({
      bodyXml: LI(5, '一') + LI(5, '二'),
      numberingXml: NUMBERING,
    })
    const parsed = await parseDocx(bytes)
    const blocks: SaveBlock[] = parsed.blocks
      .filter((b) => !b.hidden && b.docxIndex !== null)
      .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))
    const saved = await saveDocx(parsed, blocks, {
      numbering: { restartNums: [{ numId: '6', abstractNumId: '3', startOverrides: { 0: 1 } }] },
    })
    const reparsed = await parseDocx(saved)
    const def = reparsed.numbering.get('6')
    expect(def).toBeDefined()
    expect(def!.abstractNumId).toBe('3')
    expect(def!.startOverrides[0]).toBe(1)
    // Existing entries keep their original bytes
    const zip = await (await import('jszip')).default.loadAsync(saved)
    const numXml = await zip.file('word/numbering.xml')!.async('string')
    expect(numXml).toContain('<w:num w:numId="5"><w:abstractNumId w:val="3"/></w:num>')
  })

  it('newDefs: allocates a new abstractNum; creates part/rel/ContentType when numbering.xml is missing', async () => {
    const bytes = await buildDocx({ bodyXml: P2('正文') })
    const parsed = await parseDocx(bytes)
    const blocks: SaveBlock[] = parsed.blocks
      .filter((b) => !b.hidden && b.docxIndex !== null)
      .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))
    const saved = await saveDocx(parsed, blocks, {
      numbering: { newDefs: [{ numId: '10', kind: 'ordered' }] },
    })
    const reparsed = await parseDocx(saved)
    const def = reparsed.numbering.get('10')
    expect(def).toBeDefined()
    expect(def!.levels[0].numFmt).toBe('decimal')
    // numIds 1/2 from the blank-template base are also present
    expect(reparsed.numbering.get('1')!.levels[0].numFmt).toBe('bullet')
    const zip = await (await import('jszip')).default.loadAsync(saved)
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
    expect(rels).toContain('Target="numbering.xml"')
    const ct = await zip.file('[Content_Types].xml')!.async('string')
    expect(ct).toContain('PartName="/word/numbering.xml"')
    // The abstract id does not clash with the template's 0/1
    const numXml = await zip.file('word/numbering.xml')!.async('string')
    expect(numXml).toContain('<w:num w:numId="10"><w:abstractNumId w:val="2"/></w:num>')
  })

  it('with an existing numbering.xml, newDefs abstracts are inserted before w:num entries', async () => {
    const bytes = await buildDocx({ bodyXml: LI(5, '一'), numberingXml: NUMBERING })
    const parsed = await parseDocx(bytes)
    const blocks: SaveBlock[] = parsed.blocks
      .filter((b) => !b.hidden && b.docxIndex !== null)
      .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))
    const saved = await saveDocx(parsed, blocks, {
      numbering: { newDefs: [{ numId: '9', kind: 'bullet' }] },
    })
    const zip = await (await import('jszip')).default.loadAsync(saved)
    const numXml = await zip.file('word/numbering.xml')!.async('string')
    // The new abstract (id=4) comes before the first w:num; the new num goes at the end
    expect(numXml.indexOf('w:abstractNumId="4"')).toBeLessThan(numXml.indexOf('<w:num '))
    expect(numXml).toContain('<w:num w:numId="9"><w:abstractNumId w:val="4"/></w:num>')
    const reparsed = await parseDocx(saved)
    expect(reparsed.numbering.get('9')!.levels[0].numFmt).toBe('bullet')
  })
})

describe('pgBorders details', () => {
  it('parses display/offsetFrom/space/sz/color from the sides', async () => {
    const { sectionSettingsFromXml } = await import('../src/section')
    const s = sectionSettingsFromXml(
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
        '<w:pgMar w:top="1417" w:right="1134" w:bottom="1134" w:left="1417"/>' +
        '<w:pgBorders w:display="firstPage" w:offsetFrom="page">' +
        '<w:top w:val="single" w:sz="18" w:space="24" w:color="1F497D"/>' +
        '<w:left w:val="single" w:sz="18" w:space="24" w:color="1F497D"/>' +
        '<w:bottom w:val="single" w:sz="18" w:space="24" w:color="1F497D"/>' +
        '<w:right w:val="single" w:sz="18" w:space="24" w:color="1F497D"/>' +
        '</w:pgBorders></w:sectPr>',
    )
    expect(s.pageBorder).toBe(true)
    const side = { val: 'single', widthPt: 2.25, spacePt: 24, color: '1F497D' }
    expect(s.pageBorderProps).toEqual({
      display: 'firstPage',
      offsetFrom: 'page',
      spacePt: 24,
      widthPt: 2.25,
      color: '1F497D',
      sides: { top: side, left: side, bottom: side, right: side },
    })
  })

  it('keeps per-side style/width for mixed compound borders', async () => {
    const { sectionSettingsFromXml } = await import('../src/section')
    const s = sectionSettingsFromXml(
      '<w:sectPr><w:pgBorders w:offsetFrom="page">' +
        '<w:top w:val="thinThickSmallGap" w:sz="24" w:space="24" w:color="auto"/>' +
        '<w:bottom w:val="thickThinSmallGap" w:sz="24" w:space="24" w:color="auto"/>' +
        '</w:pgBorders></w:sectPr>',
    )
    expect(s.pageBorderProps?.sides).toEqual({
      top: { val: 'thinThickSmallGap', widthPt: 3, spacePt: 24 },
      bottom: { val: 'thickThinSmallGap', widthPt: 3, spacePt: 24 },
    })
    expect(s.pageBorderProps?.color).toBeUndefined()
  })

  it('art borders keep w:sz as the pattern height in points and read zOrder', async () => {
    const { sectionSettingsFromXml } = await import('../src/section')
    const s = sectionSettingsFromXml(
      '<w:sectPr><w:pgBorders w:offsetFrom="page" w:zOrder="back">' +
        '<w:top w:val="gems" w:sz="16" w:space="24" w:color="auto"/>' +
        '<w:left w:val="single" w:sz="16" w:space="24" w:color="auto"/>' +
        '</w:pgBorders></w:sectPr>',
    )
    expect(s.pageBorderProps).toEqual({
      offsetFrom: 'page',
      zOrder: 'back',
      spacePt: 24,
      widthPt: 16,
      sides: {
        top: { val: 'gems', widthPt: 16, spacePt: 24, art: true },
        left: { val: 'single', widthPt: 2, spacePt: 24 },
      },
    })
  })

  it('none-only sides leave pageBorderProps unset', async () => {
    const { sectionSettingsFromXml } = await import('../src/section')
    const s = sectionSettingsFromXml(
      '<w:sectPr><w:pgBorders><w:top w:val="none"/></w:pgBorders></w:sectPr>',
    )
    expect(s.pageBorder).toBe(false)
    expect(s.pageBorderProps).toBeUndefined()
  })
})

describe('sectPr w:lnNumType', () => {
  it('reads countBy/start/distance/restart; omitted restart is per page like Word', async () => {
    const { sectionSettingsFromXml } = await import('../src/section')
    const ln = (attrs: string) =>
      sectionSettingsFromXml(`<w:sectPr><w:lnNumType ${attrs}/></w:sectPr>`).lineNumbers
    expect(ln('w:countBy="1" w:restart="continuous"')).toEqual({
      countBy: 1,
      start: 1,
      restart: 'continuous',
    })
    expect(ln('w:countBy="5" w:start="10" w:distance="720" w:restart="newSection"')).toEqual({
      countBy: 5,
      start: 11,
      distance: 720,
      restart: 'newSection',
    })
    expect(ln('w:countBy="1"')).toEqual({ countBy: 1, start: 1, restart: 'newPage' })
    expect(ln('w:restart="bogus"')).toEqual({ countBy: 1, start: 1, restart: 'newPage' })
  })

  it('w:start counts skipped lines: the first visible number is start + 1', async () => {
    const { lineNumberingOf } = await import('../src/section')
    expect(lineNumberingOf('<w:lnNumType w:start="0"/>')?.start).toBe(1)
    expect(lineNumberingOf('<w:lnNumType w:start="4"/>')?.start).toBe(5)
    expect(lineNumberingOf('<w:lnNumType w:start="-3"/>')?.start).toBe(1)
  })

  it('is absent without the element and survives a settings round trip', async () => {
    const { sectionSettingsFromXml, applySectionSettings } = await import('../src/section')
    expect(
      sectionSettingsFromXml('<w:sectPr><w:cols w:space="425"/></w:sectPr>').lineNumbers,
    ).toBeUndefined()
    const xml =
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>' +
      '<w:lnNumType w:countBy="1" w:restart="continuous"/><w:cols w:space="425"/></w:sectPr>'
    const s = sectionSettingsFromXml(xml)
    const out = applySectionSettings(xml, { ...s, marginLeft: 1000 })
    expect(out).toContain('<w:lnNumType w:countBy="1" w:restart="continuous"/>')
  })

  it('paragraph w:suppressLineNumbers is parsed tri-state', async () => {
    const { parseDocx } = await import('../src/index')
    const bytes = await buildDocx({
      bodyXml:
        '<w:p><w:pPr><w:suppressLineNumbers/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:suppressLineNumbers w:val="0"/></w:pPr><w:r><w:t>b</w:t></w:r></w:p>' +
        P('c'),
    })
    const doc = await parseDocx(bytes)
    expect(doc.blocks.slice(0, 3).map((b) => b.format?.suppressLineNumbers)).toEqual([
      true,
      false,
      undefined,
    ])
  })

  it('style w:suppressLineNumbers is tri-state so a child style can re-enable numbering', async () => {
    const { parseDocx } = await import('../src/index')
    const bytes = await buildDocx({
      bodyXml: P('a'),
      extraStylesXml:
        '<w:style w:type="paragraph" w:styleId="Quiet"><w:name w:val="Quiet"/><w:basedOn w:val="Normal"/>' +
        '<w:pPr><w:suppressLineNumbers/></w:pPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Loud"><w:name w:val="Loud"/><w:basedOn w:val="Quiet"/>' +
        '<w:pPr><w:suppressLineNumbers w:val="0"/></w:pPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Inherit"><w:name w:val="Inherit"/><w:basedOn w:val="Quiet"/></w:style>',
    })
    const doc = await parseDocx(bytes)
    const flag = (id: string) => doc.styles.get(id)?.display?.suppressLineNumbers
    expect([flag('Quiet'), flag('Loud'), flag('Inherit')]).toEqual([true, false, true])
  })
})

describe('pgBorders writer', () => {
  const base =
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
    '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' +
    '</w:sectPr>'

  it('writes shadow/frame/display/zOrder per side and reads them back', async () => {
    const { applySectionSettings, sectionSettingsFromXml, DEFAULT_SECTION } =
      await import('../src/section')
    const side = {
      val: 'double',
      widthPt: 1.5,
      spacePt: 10,
      color: '1F497D',
      shadow: true as const,
    }
    const xml = applySectionSettings(base, {
      ...DEFAULT_SECTION,
      pageBorder: true,
      pageBorderProps: {
        display: 'notFirstPage',
        offsetFrom: 'text',
        zOrder: 'back',
        spacePt: 10,
        widthPt: 1.5,
        color: '1F497D',
        sides: { top: side, bottom: { ...side, shadow: undefined, frame: true } },
      },
    })
    expect(xml).toContain(
      '<w:pgBorders w:zOrder="back" w:display="notFirstPage" w:offsetFrom="text">',
    )
    expect(xml).toContain(
      '<w:top w:val="double" w:sz="12" w:space="10" w:color="1F497D" w:shadow="1"/>',
    )
    expect(xml).toContain(
      '<w:bottom w:val="double" w:sz="12" w:space="10" w:color="1F497D" w:frame="1"/>',
    )
    expect(xml).not.toContain('<w:left')
    const s = sectionSettingsFromXml(xml)
    expect(s.pageBorderProps?.sides).toEqual({
      top: side,
      bottom: { val: 'double', widthPt: 1.5, spacePt: 10, color: '1F497D', frame: true },
    })
  })

  it('art sides keep w:sz in points', async () => {
    const { applySectionSettings, DEFAULT_SECTION } = await import('../src/section')
    const xml = applySectionSettings(base, {
      ...DEFAULT_SECTION,
      pageBorder: true,
      pageBorderProps: {
        offsetFrom: 'page',
        spacePt: 24,
        widthPt: 16,
        sides: { top: { val: 'gems', widthPt: 16, spacePt: 24, art: true } },
      },
    })
    expect(xml).toContain('<w:top w:val="gems" w:sz="16" w:space="24" w:color="auto"/>')
  })

  it('pageBorder without props still writes the legacy box', async () => {
    const { applySectionSettings, DEFAULT_SECTION } = await import('../src/section')
    const xml = applySectionSettings(base, { ...DEFAULT_SECTION, pageBorder: true })
    expect(xml).toContain(
      '<w:pgBorders w:offsetFrom="page"><w:top w:val="single" w:sz="4" w:space="24" w:color="auto"/>',
    )
  })
})
