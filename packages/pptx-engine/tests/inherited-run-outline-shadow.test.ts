import { describe, expect, it } from 'vitest'
import { parseSlide } from '../src/parse'
import type { TextElement } from '../src/types'

const runOf = (rPr = '') => {
  const slide = parseSlide({
    path: 'ppt/slides/slide1.xml',
    slideXml:
      '<?xml version="1.0"?><p:sld xmlns:p="p" xmlns:a="a"><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>' +
      '<p:sp><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/>' +
      '<a:lstStyle><a:lvl1pPr><a:defRPr sz="4000">' +
      '<a:ln w="13500"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:ln>' +
      '<a:effectLst><a:outerShdw blurRad="60007" dist="200025" dir="15000000" sy="30000" kx="-1800000" algn="bl">' +
      '<a:srgbClr val="000000"/></a:outerShdw></a:effectLst></a:defRPr></a:lvl1pPr></a:lstStyle>' +
      `<a:p><a:r>${rPr}<a:t>Name</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
    ctx: {},
  })
  return (slide.elements[0] as TextElement).text!.paragraphs[0]!.runs[0]!
}

describe('a run under a list style with an outline and a perspective shadow', () => {
  it('takes the shadow with its scale, skew and anchor', () => {
    expect(runOf().shadow).toMatchObject({ sy: 0.3, kxDeg: -30, algn: 'bl', dirDeg: 250 })
  })

  it('is drawn with the outline, marked as not its own', () => {
    const r = runOf()
    expect(r.outline).toEqual({ color: '#112233', widthEmu: 13500 })
    expect(r.outlineInherited).toBe(true)
  })

  it('keeps an outline of its own', () => {
    const r = runOf(
      '<a:rPr><a:ln w="9525"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></a:rPr>',
    )
    expect(r.outline).toMatchObject({ color: '#FF0000', widthEmu: 9525 })
    expect(r.outlineInherited).toBeUndefined()
  })
})
