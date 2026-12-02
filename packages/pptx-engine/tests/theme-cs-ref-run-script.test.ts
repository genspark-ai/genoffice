import { describe, expect, it } from 'vitest'
import { parseSlide } from '../src/parse'
import { parseTheme } from '../src/theme'
import type { TextElement } from '../src/types'

// Office theme shape: empty <a:cs/> plus per-script entries (Arabic decks made in PowerPoint)
const THEME = parseTheme(
  '<?xml version="1.0"?><a:theme xmlns:a="a"><a:themeElements>' +
    '<a:clrScheme name="x"><a:dk1><a:srgbClr val="000000"/></a:dk1></a:clrScheme>' +
    '<a:fontScheme name="x"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>' +
    '<a:font script="Arab" typeface="Times New Roman"/></a:majorFont>' +
    '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>' +
    '<a:font script="Arab" typeface="Arial"/><a:font script="Thai" typeface="Cordia New"/></a:minorFont>' +
    '</a:fontScheme><a:fmtScheme name="x"/></a:themeElements></a:theme>',
)

const ARABIC = '\u0627\u0644\u0631\u0624\u064a\u0629'

const parseRuns = (runs: string, pPr = '') => {
  const slide = parseSlide({
    path: 'ppt/slides/slide1.xml',
    slideXml:
      '<?xml version="1.0"?><p:sld xmlns:p="p" xmlns:a="a"><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>' +
      '<p:sp><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/>' +
      '<a:lstStyle><a:lvl1pPr><a:defRPr><a:latin typeface="+mn-lt"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr></a:lstStyle>' +
      `<a:p>${pPr}${runs}</a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
    ctx: { theme: THEME },
  })
  return (slide.elements[0] as TextElement).text!.paragraphs[0]!.runs
}

describe('inherited +mn-cs re-resolves with the run script', () => {
  it('an Arabic run takes the Arab script font, not the Latin fallback', () => {
    const [r] = parseRuns(`<a:r><a:rPr lang="ar-YE"/><a:t>${ARABIC}</a:t></a:r>`)
    expect(r!.fontFamily).toBe('Arial')
  })

  it('a Thai run takes its own script entry', () => {
    const [r] = parseRuns('<a:r><a:t>\u0e2a\u0e27\u0e31\u0e2a\u0e14\u0e35</a:t></a:r>')
    expect(r!.fontFamily).toBe('Cordia New')
  })

  it('a Latin run keeps the Latin font', () => {
    const [r] = parseRuns('<a:r><a:rPr lang="en-US"/><a:t>2019</a:t></a:r>')
    expect(r!.fontFamily).toBe('Calibri')
  })

  it('a run-level +mj-cs resolves against the major script fonts', () => {
    const [r] = parseRuns(`<a:r><a:rPr><a:cs typeface="+mj-cs"/></a:rPr><a:t>${ARABIC}</a:t></a:r>`)
    expect(r!.fontFamily).toBe('Times New Roman')
  })

  it('a concrete <a:cs> on the run or the paragraph defRPr wins over the inherited ref', () => {
    const [own] = parseRuns(
      `<a:r><a:rPr><a:cs typeface="Tahoma"/></a:rPr><a:t>${ARABIC}</a:t></a:r>`,
    )
    expect(own!.fontFamily).toBe('Tahoma')
    const [para] = parseRuns(
      `<a:r><a:t>${ARABIC}</a:t></a:r>`,
      '<a:pPr><a:defRPr><a:cs typeface="Tahoma"/></a:defRPr></a:pPr>',
    )
    expect(para!.fontFamily).toBe('Tahoma')
  })
})
