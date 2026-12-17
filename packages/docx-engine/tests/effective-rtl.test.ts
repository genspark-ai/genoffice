/**
 * A run is right-to-left by w:rtl, its own or from its character style,
 * paragraph style or the document defaults; w:cs alone selects the Cs set and
 * leaves the direction alone (genoffice#2994).
 */
import { describe, expect, it } from 'vitest'
import { parseDocx } from '../src/index'
import { buildDocx } from './helpers/build-docx'

const STYLES =
  '<w:style w:type="paragraph" w:styleId="RtlPara"><w:name w:val="Rtl Para"/>' +
  '<w:rPr><w:rtl/></w:rPr></w:style>' +
  '<w:style w:type="character" w:styleId="RtlChar"><w:name w:val="Rtl Char"/>' +
  '<w:rPr><w:rtl/></w:rPr></w:style>'

const para = (rPr: string, pStyle = '') =>
  `<w:p>${pStyle ? `<w:pPr><w:pStyle w:val="${pStyle}"/></w:pPr>` : ''}` +
  `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t>12/1/2020</w:t></w:r></w:p>`

async function flags(bodyXml: string) {
  const doc = await parseDocx(await buildDocx({ bodyXml, extraStylesXml: STYLES }))
  return doc.blocks
    .filter((b) => b.runs?.length)
    .map((b) => {
      const run = b.runs![0]
      return [run.cs ?? false, run.effRtl ?? false, run.effective?.rtl ?? false]
    })
}

describe('resolved w:rtl of a run', () => {
  it('is set by an own w:rtl and by one inherited from a style', async () => {
    expect(
      await flags(
        para('<w:rtl/>') + para('', 'RtlPara') + para('<w:rStyle w:val="RtlChar"/>') + para(''),
      ),
    ).toEqual([
      [true, true, true],
      [true, true, true],
      [true, true, true],
      [false, false, false],
    ])
  })

  it('stays set beside an own w:cs, and stays off for w:cs alone', async () => {
    expect(await flags(para('<w:cs/>', 'RtlPara') + para('<w:cs/>'))).toEqual([
      [true, true, true],
      [true, false, false],
    ])
  })

  it('is cleared by an own w:rtl off under an rtl style', async () => {
    expect(
      await flags(
        para('<w:rtl w:val="0"/>', 'RtlPara') + para('<w:cs/><w:rtl w:val="0"/>', 'RtlPara'),
      ),
    ).toEqual([
      [false, false, false],
      [true, false, false],
    ])
  })

  it('reads the current properties of a run with tracked formatting', async () => {
    const tracked = '<w:rPrChange w:id="1" w:author="a"><w:rPr><w:rtl/></w:rPr></w:rPrChange>'
    expect(await flags(para(`<w:cs/>${tracked}`) + para(`<w:b/>${tracked}`, 'RtlPara'))).toEqual([
      [true, false, false],
      [true, true, true],
    ])
  })
  it('records the resolved w:rtl of the earlier formatting', async () => {
    const change = (old: string) =>
      `<w:rPrChange w:id="1" w:author="a"><w:rPr>${old}</w:rPr></w:rPrChange>`
    const doc = await parseDocx(
      await buildDocx({
        bodyXml:
          para(`<w:b/>${change('<w:rStyle w:val="RtlChar"/>')}`) +
          para(`<w:b/>${change('<w:i/>')}`, 'RtlPara') +
          para(`<w:rStyle w:val="RtlChar"/>${change('<w:i/>')}`) +
          para(`<w:rtl/>${change('<w:rtl w:val="0"/>')}`, 'RtlPara'),
        extraStylesXml: STYLES,
      }),
    )
    const olds = doc.blocks
      .filter((b) => b.runs?.length)
      .map((b) => b.runs![0].rPrChange?.old?.effRtl ?? false)
    expect(olds).toEqual([true, true, false, false])
  })
})
