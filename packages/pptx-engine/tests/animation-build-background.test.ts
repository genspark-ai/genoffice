/** The build list says which shapes animate a background, as PowerPoint for Mac writes it. */
import { describe, it, expect } from 'vitest'
import { parseSlide } from '../src/parse'
import { animPresetOf, expandPresetBody } from '../src/anim-presets'
import { getSlideAnimations, setSlideAnimations, type SlideAnimation } from '../src/index'

const FILL = '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>'
const LINE = '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'
const NONE = '<a:noFill/><a:ln><a:noFill/></a:ln>'

const sp = (id: number, paint: string, paragraphs = 1): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="600"/></a:xfrm>' +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${paint}</p:spPr>` +
  `<p:txBody><a:bodyPr/><a:lstStyle/>${'<a:p><a:r><a:t>text</a:t></a:r></a:p>'.repeat(paragraphs)}</p:txBody></p:sp>`

const CXN =
  '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="9" name="Line"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>' +
  '<p:spPr><a:xfrm><a:off x="0" y="900"/><a:ext cx="1000" cy="0"/></a:xfrm>' +
  `<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>${LINE}</p:spPr></p:cxnSp>`

const PIC =
  '<p:pic><p:nvPicPr><p:cNvPr id="10" name="Pic"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
  '<p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
  '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="600"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
const GROUP =
  '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="11" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="600"/>' +
  '<a:chOff x="0" y="0"/><a:chExt cx="1000" cy="600"/></a:xfrm></p:grpSpPr>' +
  `${sp(12, FILL)}${sp(13, FILL)}</p:grpSp>`
const frame = (id: number, graphic: string): string =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="F${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
  '<p:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="600"/></p:xfrm>' +
  `<a:graphic>${graphic}</a:graphic></p:graphicFrame>`
const TABLE = frame(
  14,
  '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>' +
    '<a:tblGrid><a:gridCol w="1000"/></a:tblGrid><a:tr h="600"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>' +
    '<a:p><a:r><a:t>cell</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData>',
)
const CHART = frame(
  15,
  '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
    '<c:chart xmlns:c="c" xmlns:r="r" r:id="rId3"/></a:graphicData>',
)

const slideOf = (timing = '') =>
  parseSlide({
    path: 'ppt/slides/slide1.xml',
    slideXml:
      '<?xml version="1.0"?><p:sld xmlns:p="p" xmlns:a="a"><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>' +
      sp(2, FILL) +
      sp(3, `<a:noFill/>${LINE}`) +
      sp(4, NONE) +
      sp(5, FILL, 2) +
      CXN +
      PIC +
      GROUP +
      TABLE +
      CHART +
      `</p:spTree></p:cSld>${timing}</p:sld>`,
    ctx: {},
  })

const fade = (spid: number, patch: Partial<SlideAnimation> = {}): SlideAnimation => ({
  spid,
  effect: 'fade',
  trigger: 'onClick',
  durationMs: 500,
  delayMs: 0,
  ...patch,
})
const buildList = (suffix: string): string[] => suffix.match(/<p:bldP\b[^>]*>/g) ?? []

describe('p:bldP animBg', () => {
  it('is written for a shape with a fill or a line, not for one with neither; a connector has no entry and no group', () => {
    const slide = slideOf()
    const anims = [2, 3, 4, 9].map((spid) => fade(spid))
    setSlideAnimations(slide, anims)
    expect(buildList(slide.bodySuffix)).toEqual([
      '<p:bldP spid="2" grpId="0" animBg="1"/>',
      '<p:bldP spid="3" grpId="0" animBg="1"/>',
      '<p:bldP spid="4" grpId="0"/>',
    ])
    const nodes = slide.bodySuffix.match(/<p:cTn [^>]*presetID[^>]*>/g)!
    expect(nodes.map((n) => / grpId="/.test(n))).toEqual([true, true, true, false])
    expect(getSlideAnimations(slide)).toEqual(anims)
  })

  it('stays on a text build, and goes on an effect appended to the list', () => {
    const slide = slideOf()
    const paragraphs = [fade(5, { paragraph: 0 }), fade(5, { paragraph: 1, trigger: 'withPrev' })]
    setSlideAnimations(slide, paragraphs)
    expect(buildList(slide.bodySuffix)).toEqual([
      '<p:bldP spid="5" grpId="0" build="allAtOnce" animBg="1"/>',
    ])
    setSlideAnimations(slide, [...paragraphs, fade(2), fade(9)])
    expect(buildList(slide.bodySuffix)).toEqual([
      '<p:bldP spid="5" grpId="0" build="allAtOnce" animBg="1"/>',
      '<p:bldP spid="2" grpId="0" animBg="1"/>',
    ])
  })

  it('an entry the file has stays as the file wrote it when another effect is added', () => {
    const slide = slideOf()
    setSlideAnimations(slide, [fade(2), fade(4)])
    const older = slide.bodySuffix
      .replace(' animBg="1"', '')
      .replace('<p:bldP spid="4" grpId="0"/>', '<p:bldP spid="4" grpId="0" animBg="1"/>')
    const opened = slideOf(older)
    setSlideAnimations(opened, [fade(3), ...getSlideAnimations(opened)])
    expect(buildList(opened.bodySuffix)).toEqual([
      '<p:bldP spid="3" grpId="0" animBg="1"/>',
      '<p:bldP spid="2" grpId="0"/>',
      '<p:bldP spid="4" grpId="0" animBg="1"/>',
    ])
  })
})

describe('targets PowerPoint builds another way', () => {
  it('a picture, a group and a table have no entry and no group; a chart builds as one graphic', () => {
    const slide = slideOf()
    const anims = [2, 10, 11, 14, 15].map((spid) => fade(spid))
    setSlideAnimations(slide, anims)
    expect(/<p:bldLst>.*<\/p:bldLst>/.exec(slide.bodySuffix)![0]).toBe(
      '<p:bldLst><p:bldP spid="2" grpId="0" animBg="1"/>' +
        '<p:bldGraphic spid="15" grpId="0"><p:bldAsOne/></p:bldGraphic></p:bldLst>',
    )
    const nodes = slide.bodySuffix.match(/<p:cTn [^>]*presetID[^>]*>/g)!
    expect(nodes.map((n) => / grpId="0"/.test(n))).toEqual([true, false, false, false, true])
    expect(getSlideAnimations(slide)).toEqual(anims)
  })

  it('a second effect on a chart takes the next group; an appended one adds its entry once', () => {
    const slide = slideOf()
    setSlideAnimations(slide, [fade(15), fade(15, { effect: 'wipe' })])
    expect(slide.bodySuffix.match(/<p:bldGraphic\b[^>]*>/g)).toEqual([
      '<p:bldGraphic spid="15" grpId="0">',
      '<p:bldGraphic spid="15" grpId="1">',
    ])
    const opened = slideOf(slide.bodySuffix)
    setSlideAnimations(opened, [fade(10), ...getSlideAnimations(opened)])
    expect(opened.bodySuffix.match(/<p:bld(?:P|Graphic)\b[^>]*>/g)).toEqual([
      '<p:bldGraphic spid="15" grpId="0">',
      '<p:bldGraphic spid="15" grpId="1">',
    ])
    // an effect taken off the chart takes its entry along; a chart built in parts keeps its own
    const parts =
      '<p:bldGraphic spid="15" grpId="0"><p:bldSub><a:bldChart bld="series"/></p:bldSub></p:bldGraphic>'
    const bySeries = slideOf(
      opened.bodySuffix.replace(
        '<p:bldGraphic spid="15" grpId="0"><p:bldAsOne/></p:bldGraphic>',
        parts,
      ),
    )
    setSlideAnimations(bySeries, getSlideAnimations(bySeries).slice(1, 2))
    expect(/<p:bldLst>.*<\/p:bldLst>/.exec(bySeries.bodySuffix)![0]).toBe(
      `<p:bldLst>${parts}</p:bldLst>`,
    )
    setSlideAnimations(opened, getSlideAnimations(opened).slice(0, 2))
    expect(opened.bodySuffix.match(/<p:bld(?:P|Graphic)\b[^>]*>/g)).toEqual([
      '<p:bldGraphic spid="15" grpId="0">',
    ])
    setSlideAnimations(opened, getSlideAnimations(opened).slice(0, 1))
    expect(opened.bodySuffix).not.toContain('bldLst')
  })

  it('a file that gave a picture a group and an entry reads the same and keeps both', () => {
    const slide = slideOf()
    setSlideAnimations(slide, [fade(4)])
    const older = slide.bodySuffix.replace(/spid="4"/g, 'spid="10"')
    const opened = slideOf(older)
    expect(getSlideAnimations(opened)).toEqual([fade(10)])
    setSlideAnimations(opened, [...getSlideAnimations(opened), fade(2)])
    expect(buildList(opened.bodySuffix)).toEqual([
      '<p:bldP spid="10" grpId="0"/>',
      '<p:bldP spid="2" grpId="0" animBg="1"/>',
    ])
  })
})

describe('exit Shape', () => {
  it("is written with PowerPoint's default, Out", () => {
    const def = animPresetOf('shapeOut')!
    expect([def.id, def.cls, def.sub]).toEqual([6, 'exit', 32])
    expect(expandPresetBody(def.body, '<p:spTgt spid="2"/>')).toContain('filter="circle(out)"')
  })

  it('a file with the In variant reads as Shape > In and is written back the same', () => {
    const slide = slideOf()
    setSlideAnimations(slide, [fade(2, { effect: 'shapeOut', durationMs: 2000 })])
    expect(slide.bodySuffix).toContain('presetID="6" presetClass="exit" presetSubtype="32"')
    const inward = slide.bodySuffix
      .replace('presetSubtype="32"', 'presetSubtype="16"')
      .replace('circle(out)', 'circle(in)')
    const opened = slideOf(inward)
    const [read] = getSlideAnimations(opened)
    expect(read).toMatchObject({ effect: 'shapeOut', variant: 'in' })
    setSlideAnimations(opened, [read!, fade(3)])
    expect(opened.bodySuffix).toContain('filter="circle(in)"')
    expect(opened.bodySuffix).not.toContain('circle(out)')
  })
})
