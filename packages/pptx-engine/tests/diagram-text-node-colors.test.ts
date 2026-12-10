import { describe, expect, it } from 'vitest'
import { parseSlide } from '../src/parse'
import { parseTheme } from '../src/theme'
import type { PassthroughElement, TextElement } from '../src/types'

const THEME = parseTheme(
  '<?xml version="1.0"?><a:theme xmlns:a="a"><a:themeElements>' +
    '<a:clrScheme name="x"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1></a:clrScheme>' +
    '<a:fontScheme name="x"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>' +
    '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>' +
    '<a:font script="Arab" typeface="Arial"/></a:minorFont>' +
    '</a:fontScheme><a:fmtScheme name="x"/></a:themeElements></a:theme>',
)

const ARABIC = '\u062a\u0634\u062c\u064a\u0639'

const FRAME =
  '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Diagram 1"/></p:nvGraphicFramePr>' +
  '<p:xfrm><a:off x="0" y="0"/><a:ext cx="4000" cy="3000"/></p:xfrm>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">' +
  '<dgm:relIds xmlns:dgm="dgm" r:dm="rId1" r:lo="rId2" r:qs="rId3" r:cs="rId4"/>' +
  '</a:graphicData></a:graphic></p:graphicFrame>'

// Basic Pyramid: the level trapezoid carries no text of its own, levelTx lays it out
const LAYOUT =
  '<dgm:layoutDef xmlns:dgm="dgm" uniqueId="urn:microsoft.com/office/officeart/2005/8/layout/pyramid1">' +
  '<dgm:layoutNode name="Name0"><dgm:alg type="pyra"/><dgm:forEach name="Name7" axis="ch" ptType="node">' +
  '<dgm:layoutNode name="Name8"><dgm:alg type="composite"/>' +
  '<dgm:layoutNode name="level"><dgm:alg type="sp"/><dgm:shape type="trapezoid"/></dgm:layoutNode>' +
  '<dgm:layoutNode name="levelTx" styleLbl="revTx"><dgm:varLst/><dgm:alg type="tx"/>' +
  '<dgm:shape type="rect" hideGeom="1"/></dgm:layoutNode>' +
  '</dgm:layoutNode></dgm:forEach></dgm:layoutNode></dgm:layoutDef>'

const DATA =
  '<dgm:dataModel xmlns:dgm="dgm" xmlns:a="a"><dgm:ptLst>' +
  `<dgm:pt modelId="{N}"><dgm:prSet/><dgm:t><a:p><a:r><a:t>${ARABIC}</a:t></a:r></a:p></dgm:t></dgm:pt>` +
  '<dgm:pt modelId="{L}" type="pres"><dgm:prSet presAssocID="{N}" presName="level" presStyleLbl="node1"/></dgm:pt>' +
  '<dgm:pt modelId="{T}" type="pres"><dgm:prSet presAssocID="{N}" presName="levelTx" presStyleLbl="revTx"/></dgm:pt>' +
  '</dgm:ptLst></dgm:dataModel>'

const COLORS =
  '<dgm:colorsDef xmlns:dgm="dgm" xmlns:a="a">' +
  '<dgm:styleLbl name="node1"><dgm:txFillClrLst/></dgm:styleLbl>' +
  '<dgm:styleLbl name="revTx"><dgm:txFillClrLst meth="repeat"><a:srgbClr val="C00000"/></dgm:txFillClrLst></dgm:styleLbl>' +
  '</dgm:colorsDef>'

const DRAWING =
  '<dsp:drawing xmlns:dsp="dsp" xmlns:a="a"><dsp:spTree><dsp:nvGrpSpPr/><dsp:grpSpPr/>' +
  '<dsp:sp modelId="{L}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>' +
  '<dsp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000" cy="1000"/></a:xfrm>' +
  '<a:prstGeom prst="trapezoid"><a:avLst/></a:prstGeom></dsp:spPr>' +
  '<dsp:style><a:lnRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef>' +
  '<a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dsp:style>' +
  `<dsp:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ar-YE" sz="6100"/><a:t>${ARABIC}</a:t></a:r></a:p></dsp:txBody>` +
  '<dsp:txXfrm><a:off x="0" y="0"/><a:ext cx="2000" cy="1000"/></dsp:txXfrm></dsp:sp>' +
  '</dsp:spTree></dsp:drawing>'

const runOf = (layout?: string) => {
  const slide = parseSlide({
    path: 'ppt/slides/slide1.xml',
    slideXml:
      '<?xml version="1.0"?><p:sld xmlns:p="p" xmlns:a="a" xmlns:r="r"><p:cSld>' +
      `<p:spTree><p:nvGrpSpPr/><p:grpSpPr/>${FRAME}</p:spTree></p:cSld></p:sld>`,
    ctx: {
      theme: THEME,
      diagramDrawings: new Map([['rId1', DRAWING]]),
      diagramDatas: new Map([['rId1', DATA]]),
      diagramColors: new Map([['rId4', COLORS]]),
      ...(layout ? { diagramLayouts: new Map([['rId2', layout]]) } : {}),
    },
  })
  const shapes = (slide.elements[0] as PassthroughElement).previewShapes as TextElement[]
  return shapes.find((s) => s.text)!.text!.paragraphs[0]!.runs[0]!
}

describe('cached SmartArt text', () => {
  it('takes the colours of the text node PowerPoint lays it out with', () => {
    expect(runOf(LAYOUT).color).toBe('#C00000')
  })

  it('keeps the cached colour when the layout part is not there', () => {
    expect(runOf().color).toBe('#FFFFFF')
  })

  it('sets Arabic in the theme minor font for its script', () => {
    expect(runOf(LAYOUT).fontFamily).toBe('Arial')
  })
})
