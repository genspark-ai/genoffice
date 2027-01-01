import { describe, expect, it } from 'vitest'
import {
  applyPageNumType,
  applySectionSettings,
  applySectionStartType,
  applyTitlePg,
  patchImageParagraphXml,
  patchTableCellTexts,
  sectionFromSectPr,
} from '../src'
import { setCaptionNumberingXml } from '../src/caption-numbering'
import { regroupDrawings } from '../src/group-drawings'
import { IMAGE_PARAGRAPH_XML } from './helpers/build-docx'

const by = 'w:id="7" w:author="Ann" w:date="2026-01-01T00:00:00Z"'
const cellChange = `<w:tcPrChange ${by}><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr></w:tcPrChange>`
const runChange = `<w:rPrChange ${by}><w:rPr><w:i/></w:rPr></w:rPrChange>`
const paraChange = `<w:pPrChange ${by}><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange>`

// the record of a tracked change holds the old properties in an element of the same name
describe('an edit next to a tracked change of properties keeps its record whole', () => {
  it.each([
    [
      'cell',
      `<w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${cellChange}</w:tcPr>`,
      '<w:rPr><w:b/></w:rPr>',
    ],
    ['text', '<w:tcPr/>', `<w:rPr><w:b/>${runChange}</w:rPr>`],
  ])('in the text of a table cell: the %s format', (_name, tcPr, rPr) => {
    const cell = (text: string) =>
      `<w:tbl><w:tr><w:tc>${tcPr}<w:p><w:r>${rPr}<w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`
    expect(patchTableCellTexts(cell('old'), [[['new']]])).toBe(cell('new'))
  })

  it('in the alignment of a picture: the picture moves, the record stays', () => {
    const picture = (jc: string) =>
      IMAGE_PARAGRAPH_XML.replace(
        '<w:p>',
        `<w:p><w:pPr><w:spacing w:after="60"/>${jc}${paraChange}</w:pPr>`,
      )
    const centered = picture('<w:jc w:val="center"/>')
    expect(patchImageParagraphXml(picture(''), { align: 'center' })).toBe(centered)
    expect(patchImageParagraphXml(centered, { align: null })).toBe(picture(''))
    const spaced = picture('<w:jc w:val="right" />')
    expect(patchImageParagraphXml(spaced, { align: 'center' })).toBe(centered)
  })

  it('in the number format of a caption, which keeps the look of the number', () => {
    const look = `<w:rPr><w:b/>${runChange}</w:rPr>`
    const number = `<w:r><w:rPr/><w:t></w:t></w:r><w:r>${look}<w:t>1</w:t></w:r>`
    const xml = `<w:p><w:fldSimple w:instr=" SEQ Figure \\* ARABIC ">${number}</w:fldSimple></w:p>`
    const roman = setCaptionNumberingXml(xml, 'Figure', { format: 'ROMAN', chapter: null })!
    expect(roman).toContain('ROMAN')
    expect(roman).toContain(`<w:r>${look}<w:t>`)
    expect(roman.replaceAll(look, '')).not.toContain('rPr')
  })

  it('in the number of a caption that is a field of several runs, with its chapter', () => {
    const run = (look: string, xml: string) => `<w:r>${look}${xml}</w:r>`
    const field = (look: string, instr: string, result: string) =>
      run(look, '<w:fldChar w:fldCharType="begin"/>') +
      run(look, `<w:instrText xml:space="preserve"> ${instr} </w:instrText>`) +
      run(look, '<w:fldChar w:fldCharType="separate"/>') +
      run(look, `<w:t>${result}</w:t>`) +
      run(look, '<w:fldChar w:fldCharType="end"/>')
    const caption = (look: string) =>
      `<w:p>${field(look, 'STYLEREF 1 \\s', '2')}${run(look, '<w:t>.</w:t>')}${field(look, 'SEQ Figure \\* ARABIC', '3')}</w:p>`
    const tracked = `<w:rPr><w:b/>${runChange}</w:rPr>`
    const chapter = { style: 1, sep: 'period' } as const
    for (const numbering of [
      { format: 'ROMAN', chapter },
      { format: 'ARABIC', chapter: null },
    ] as const) {
      const plain = setCaptionNumberingXml(caption('<w:rPr/>'), 'Figure', numbering)!
      const saved = setCaptionNumberingXml(caption(tracked), 'Figure', numbering)
      expect(saved?.replaceAll(tracked, '<w:rPr/>')).toBe(plain)
    }
  })

  it('in a paragraph whose content moves up to the one before it', () => {
    const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`
    const carried = `<w:p><w:pPr><w:keepNext/>${paraChange}</w:pPr>${run('b')}</w:p>`
    expect(regroupDrawings([`<w:p>${run('a')}</w:p>`, carried], [], [1], 1)).toEqual([
      `<w:p>${run('a')}${run('b')}</w:p>`,
      '',
    ])
  })

  it('in the page setup of a section', () => {
    const change = `<w:sectPrChange ${by}><w:sectPr><w:type w:val="oddPage"/><w:pgSz w:w="1" w:h="2"/></w:sectPr></w:sectPrChange>`
    const section = (own: string) => `<w:sectPr>${own}${change}</w:sectPr>`
    const size = '<w:pgSz w:w="11906" w:h="16838"/>'
    const paged = section(`${size}<w:titlePg/>`)
    expect(applyTitlePg(section(size), true)).toBe(paged)
    expect(applyTitlePg(paged, false)).toBe(section(size))
    expect(applySectionStartType(section(size), 'nextPage')).toBe(section(size))
    const numbered = section(`${size}<w:pgNumType w:fmt="lowerRoman"/>`)
    expect(applyPageNumType(section(size), 'lowerRoman', undefined)).toBe(numbered)
  })

  it('in the page setup of a section, where settings that are only in the record stay there', () => {
    const page =
      '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>'
    const before =
      '<w:type w:val="oddPage"/>' +
      page +
      '<w:pgBorders><w:top w:val="single" w:sz="4" w:space="24" w:color="auto"/></w:pgBorders>' +
      '<w:lnNumType w:countBy="1"/><w:pgNumType w:fmt="lowerRoman" w:start="5"/><w:cols w:num="2" w:space="708"/>' +
      '<w:formProt w:val="0"/><w:vAlign w:val="center"/><w:noEndnote/><w:titlePg/>' +
      '<w:textDirection w:val="tbRl"/><w:bidi/><w:docGrid w:type="lines" w:linePitch="312"/>'
    const record = `<w:sectPrChange ${by}><w:sectPr>${before}</w:sectPr></w:sectPrChange>`
    const xml = `<w:sectPr>${page}${record}</w:sectPr>`
    const now = sectionFromSectPr(xml, 0, 0)
    expect(now).toEqual({
      ...sectionFromSectPr(`<w:sectPr>${page}</w:sectPr>`, 0, 0),
      sectPrXml: xml,
    })
    // the steps of a save after the top margin was changed
    let saved = applySectionSettings(xml, { ...now.settings, marginTop: 2000 })
    saved = applyTitlePg(applySectionStartType(saved, now.startType), now.titlePg)
    const alone = applySectionSettings(`<w:sectPr>${page}</w:sectPr>`, {
      ...now.settings,
      marginTop: 2000,
    })
    expect(saved.replace(record, '')).toBe(alone)
    expect(saved).toContain(record)
    expect(alone).not.toMatch(/lnNumType|pgBorders|vAlign|titlePg|w:type|bidi/)
  })
})
