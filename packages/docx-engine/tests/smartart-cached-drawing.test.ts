import { describe, expect, it } from 'vitest'
import { parseDocx } from '../src/index'
import { buildDocx } from './helpers/build-docx'

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const DGM_NS = 'http://schemas.openxmlformats.org/drawingml/2006/diagram'

const DIAGRAM_P =
  '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="5486400" cy="3200400"/>' +
  `<a:graphic><a:graphicData uri="${DGM_NS}">` +
  `<dgm:relIds xmlns:dgm="${DGM_NS}" r:dm="rId40" r:lo="rId41" r:qs="rId42" r:cs="rId43"/>` +
  '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'

const STYLE = (fontRef: string): string =>
  '<dsp:style><a:lnRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef>' +
  '<a:fillRef idx="3"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef>' +
  `<a:effectRef idx="2"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef>${fontRef}</dsp:style>`

const WEDGE =
  '<dsp:sp modelId="{1}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>' +
  '<dsp:spPr><a:xfrm rot="5400000"><a:off x="2775204" y="182422"/><a:ext cx="1385773" cy="1385773"/></a:xfrm>' +
  '<a:prstGeom prst="pieWedge"><a:avLst/></a:prstGeom>' +
  '<a:gradFill rotWithShape="0"><a:gsLst>' +
  '<a:gs pos="0"><a:srgbClr val="203050"/></a:gs><a:gs pos="100000"><a:srgbClr val="405070"/></a:gs>' +
  '</a:gsLst><a:lin ang="16200000" scaled="0"/></a:gradFill><a:ln><a:noFill/></a:ln></dsp:spPr>' +
  STYLE('<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>') +
  '<dsp:txBody><a:bodyPr lIns="85344" tIns="85344" rIns="85344" bIns="85344" anchor="ctr"><a:noAutofit/></a:bodyPr>' +
  '<a:lstStyle/><a:p><a:pPr marL="0" lvl="0" indent="0" algn="ctr" rtl="1"><a:buNone/></a:pPr>' +
  '<a:r><a:rPr lang="ar-SA" sz="1200" b="1"/><a:t>Sector</a:t></a:r></a:p></dsp:txBody>' +
  '<dsp:txXfrm rot="-5400000"><a:off x="2775204" y="588306"/><a:ext cx="979889" cy="979889"/></dsp:txXfrm></dsp:sp>'

const BOX =
  '<dsp:sp modelId="{2}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>' +
  '<dsp:spPr><a:xfrm><a:off x="3242462" y="0"/><a:ext cx="1580997" cy="1024128"/></a:xfrm>' +
  '<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>' +
  '<a:solidFill><a:schemeClr val="lt1"><a:alpha val="90000"/></a:schemeClr></a:solidFill></dsp:spPr>' +
  STYLE('<a:fontRef idx="minor"/>') +
  '<dsp:txBody><a:bodyPr lIns="95250" tIns="95250" rIns="95250" bIns="95250" anchor="t"/><a:lstStyle/>' +
  '<a:p><a:pPr marL="228600" lvl="1" indent="-228600" algn="r" rtl="1"><a:buChar char="&#8226;&#8226;"/></a:pPr>' +
  '<a:r><a:rPr lang="ar-YE" sz="2000"/><a:t>363 sites</a:t></a:r></a:p></dsp:txBody>' +
  '<dsp:txXfrm><a:off x="3739258" y="22497"/><a:ext cx="1061704" cy="723102"/></dsp:txXfrm></dsp:sp>'

const ARROW =
  '<dsp:sp modelId="{3}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>' +
  '<dsp:spPr><a:xfrm rot="10800000" flipH="true"><a:off x="2503970" y="1312164"/><a:ext cx="478459" cy="416052"/></a:xfrm>' +
  '<a:prstGeom prst="leftCircularArrow"><a:avLst/></a:prstGeom>' +
  '<a:solidFill><a:schemeClr val="accent1"><a:tint val="60000"/></a:schemeClr></a:solidFill></dsp:spPr>' +
  STYLE('<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>') +
  '</dsp:sp>'

const PLAIN =
  '<dsp:sp modelId="{4}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>' +
  '<dsp:spPr><a:xfrm rot="5400000" flipV="1"><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="112233"/></a:solidFill></dsp:spPr>' +
  '<dsp:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1000"><a:solidFill><a:sysClr val="windowText" lastClr="FF0000"/></a:solidFill></a:rPr>' +
  '<a:t>Turned</a:t></a:r></a:p></dsp:txBody></dsp:sp>'

const DRAWING_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  `<dsp:drawing xmlns:dgm="${DGM_NS}" xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="${A_NS}">` +
  '<dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>' +
  WEDGE +
  BOX +
  ARROW +
  PLAIN +
  '</dsp:spTree></dsp:drawing>'

async function parseShapes() {
  const bytes = await buildDocx({
    bodyXml: DIAGRAM_P,
    extraRels:
      '<Relationship Id="rId40" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="diagrams/data1.xml"/>',
    extraParts: [
      {
        path: 'word/diagrams/data1.xml',
        xml: `<dgm:dataModel xmlns:dgm="${DGM_NS}" xmlns:a="${A_NS}"><dgm:ptLst/></dgm:dataModel>`,
        contentType: 'application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml',
      },
      {
        path: 'word/diagrams/drawing1.xml',
        xml: DRAWING_XML,
        contentType: 'application/vnd.ms-office.drawingml.diagramDrawing+xml',
      },
    ],
  })
  const parsed = await parseDocx(bytes)
  const diagram = parsed.blocks.find((b) => b.diagramDisplay)?.diagramDisplay
  expect(diagram).toBeTruthy()
  return diagram!.shapes
}

describe('cached SmartArt drawing (genoffice#2994)', () => {
  it('a gradient-filled shape keeps a fill', async () => {
    const [wedge] = await parseShapes()
    expect(wedge.prst).toBe('pieWedge')
    expect(wedge.fillHex).toBe('304060')
    expect(wedge.rotDeg).toBe(90)
  })

  it('reads a flip written as 1 or true', async () => {
    const shapes = await parseShapes()
    expect(shapes.filter((s) => s.flipH).length).toBe(1)
    expect(shapes.filter((s) => s.flipV).length).toBe(1)
  })

  it('text takes the frame of dsp:txXfrm and the net turn of shape and text', async () => {
    const [wedge] = await parseShapes()
    expect(wedge.textBox).toEqual({ xPx: 291, yPx: 62, wPx: 103, hPx: 103 })
    expect(wedge.textAnchor).toBe('ctr')
    expect(wedge.textInsetsPx).toEqual({ l: 9, t: 9, r: 9, b: 9 })
    expect(wedge.textBold).toBe(true)
    expect(wedge.paras).toEqual([{ text: 'Sector', align: 'center', rtl: true }])
  })

  it('a run without its own fill takes the font colour of the shape style, else the text default', async () => {
    const [wedge, box] = await parseShapes()
    expect(wedge.textColorHex).toBe('FFFFFF')
    expect(box.textColorHex).toBe('000000')
  })

  it('a bulleted paragraph keeps one bullet glyph, its direction and hanging indent', async () => {
    const [, box] = await parseShapes()
    expect(box.textAnchor).toBe('t')
    expect(box.paras).toEqual([
      {
        text: '363 sites',
        align: 'right',
        rtl: true,
        bullet: '\u2022',
        marginPx: 24,
        indentPx: -24,
      },
    ])
  })

  it('a scheme fill applies its colour transforms', async () => {
    const [, box, arrow] = await parseShapes()
    expect(box.fillHex).toBe('FFFFFF')
    expect(arrow.fillHex).not.toBe(box.fillHex)
    expect(arrow.fillHex).toMatch(/^[0-9A-F]{6}$/)
  })

  it('a shape without dsp:txXfrm keeps its text inside the shape', async () => {
    const plain = (await parseShapes())[3]
    expect(plain.texts).toEqual(['Turned'])
    expect(plain.textColorHex).toBe('FF0000')
    expect(plain.textBox).toBeUndefined()
    expect(plain.paras).toBeUndefined()
  })
})
