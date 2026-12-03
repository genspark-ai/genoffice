import { describe, it, expect } from 'vitest'
import { parseSlide } from '../src/parse'
import type { PassthroughElement, TextElement } from '../src/types'

const slideWith = (body: string) =>
  '<?xml version="1.0"?><p:sld xmlns:p="p" xmlns:a="a" xmlns:r="r"><p:cSld>' +
  `<p:spTree><p:nvGrpSpPr/><p:grpSpPr/>${body}</p:spTree></p:cSld></p:sld>`

const FRAME =
  '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Diagram 1"/></p:nvGraphicFramePr>' +
  '<p:xfrm><a:off x="100" y="200"/><a:ext cx="4000" cy="3000"/></p:xfrm>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">' +
  '<dgm:relIds xmlns:dgm="dgm" r:dm="rId1" r:lo="rId2" r:qs="rId3" r:cs="rId4"/>' +
  '</a:graphicData></a:graphic></p:graphicFrame>'

const BOX =
  '<dsp:sp modelId="{A}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>' +
  '<dsp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="500"/></a:xfrm>' +
  '<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom></dsp:spPr></dsp:sp>'

const connector = (extra = '') =>
  '<dsp:sp modelId="{B}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>' +
  '<dsp:spPr><a:xfrm><a:off x="500" y="500"/><a:ext cx="1000" cy="200"/></a:xfrm>' +
  '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="0" b="0"/><a:pathLst><a:path>' +
  '<a:moveTo><a:pt x="1000" y="0"/></a:moveTo><a:lnTo><a:pt x="1000" y="100"/></a:lnTo>' +
  '<a:lnTo><a:pt x="0" y="100"/></a:lnTo><a:lnTo><a:pt x="0" y="200"/></a:lnTo>' +
  '</a:path></a:pathLst></a:custGeom><a:noFill/>' +
  '<a:ln w="25400"><a:solidFill><a:srgbClr val="3F6696"/></a:solidFill></a:ln></dsp:spPr>' +
  `${extra}</dsp:sp>`

const previewOf = (sps: string) => {
  const slide = parseSlide({
    path: 'ppt/slides/slide1.xml',
    slideXml: slideWith(FRAME),
    ctx: {
      diagramDrawings: new Map([
        [
          'rId1',
          '<dsp:drawing xmlns:dsp="dsp" xmlns:a="a"><dsp:spTree><dsp:nvGrpSpPr/><dsp:grpSpPr/>' +
            `${sps}</dsp:spTree></dsp:drawing>`,
        ],
      ]),
    },
  })
  return (slide.elements[0] as PassthroughElement).previewShapes as TextElement[]
}

describe('SmartArt connector lines', () => {
  it('an org-chart elbow keeps its custom path and stroke', () => {
    const [, line] = previewOf(BOX + connector())
    expect(line!.customGeometry?.path).toBe('M 1 0 L 1 0.5 L 0 0.5 L 0 1')
    expect(line!.stroke?.width).toBe(25400)
  })

  it('a connector with its own text frame keeps the path on the shape half', () => {
    const shapes = previewOf(
      BOX +
        connector(
          '<dsp:txBody><a:bodyPr/><a:p><a:endParaRPr lang="en-US"/></a:p></dsp:txBody>' +
            '<dsp:txXfrm><a:off x="900" y="550"/><a:ext cx="200" cy="100"/></dsp:txXfrm>',
        ),
    )
    expect(shapes[1]!.customGeometry?.path).toBe('M 1 0 L 1 0.5 L 0 0.5 L 0 1')
  })
})
