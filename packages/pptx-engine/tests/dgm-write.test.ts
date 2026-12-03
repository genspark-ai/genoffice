import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { validatePptx as validatePptxParts } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import { dgmBaseId, dgmPartId, patchDgmDataText } from '../src/dgm-model'
import {
  addDiagram,
  addElement,
  buildDgmColorsXml,
  buildDgmDataXml,
  buildDgmDrawingXml,
  buildDgmLayoutXml,
  buildDgmQuickStyleXml,
  convertTextToDiagram,
  copyElementData,
  createBlankPptx,
  deleteElement,
  dgmLayoutId,
  duplicateSlide,
  openPptx,
  ownDgmLayout,
  ownDgmLayoutVersion,
  pasteElements,
  readDgmItems,
  savePptx,
  setDiagramFormat,
  setDiagramItems,
  slideMinorFace,
  DGM_CONTENT_TYPES,
  DGM_REL_TYPES,
  type OpenedPptx,
  type PassthroughElement,
  type SmartArtItem,
  type TextElement,
} from '../src/index'

const FRAME = { x: 914400, y: 914400, cx: 6096000, cy: 1828800 }
// the first definition: as the current one, without a step's own height and at its numbers
const V1_LAYOUT = buildDgmLayoutXml('basicProcess')
  .replace(
    '<dgm:constr type="h" refType="w" fact="0.6"/><dgm:constr type="lMarg"',
    '<dgm:constr type="lMarg"',
  )
  .replace('refForName="step" fact="0.4"/>', 'refForName="step" fact="0.35"/>')
const THREE = ['One', 'Two', 'Three']

async function deck(items: SmartArtItem[] = THREE) {
  const opened = await openPptx(await createBlankPptx())
  const r = addDiagram(opened, 0, { layout: 'basicProcess', items, offset: FRAME })!
  expect(r).not.toBeNull()
  return { opened, id: r.elementId }
}

const parts = (o: OpenedPptx, prefix = 'ppt/diagrams/') =>
  [...o.archive.entries.keys()].filter((p) => p.startsWith(prefix)).sort()
const text = (o: OpenedPptx, path: string) => o.archive.readText(path)!
const frame = (o: OpenedPptx, slide = 0) =>
  o.deck.slides[slide]!.elements.find(
    (e) => e.type === 'passthrough' && e.kind === 'smartart',
  ) as PassthroughElement
const previewTexts = (el: PassthroughElement) =>
  (el.previewShapes ?? []).flatMap((s) =>
    ((s as TextElement).text?.paragraphs ?? []).map((p) => p.runs.map((r) => r.text).join('')),
  )
const unzip = async (bytes: Uint8Array) => {
  const zip = await JSZip.loadAsync(bytes)
  const read = (path: string) => zip.file(path)!.async('string')
  return {
    zip,
    read,
    names: Object.keys(zip.files)
      .filter((n) => !n.endsWith('/'))
      .sort(),
  }
}

describe('the parts of a real diagram', () => {
  it('writes five parts, their relationships and content types, and a frame that names four', async () => {
    const { opened } = await deck()
    expect(parts(opened)).toEqual([
      'ppt/diagrams/colors1.xml',
      'ppt/diagrams/data1.xml',
      'ppt/diagrams/drawing1.xml',
      'ppt/diagrams/layout1.xml',
      'ppt/diagrams/quickStyle1.xml',
    ])
    const rels = opened.archive.readRels('ppt/slides/slide1.xml')
    const byType = new Map([...rels.values()].map((r) => [r.type, r]))
    for (const kind of ['data', 'layout', 'quickStyle', 'colors', 'drawing'] as const) {
      expect(byType.get(DGM_REL_TYPES[kind])?.target, kind).toBe(`../diagrams/${kind}1.xml`)
      expect(text(opened, '[Content_Types].xml')).toContain(
        `<Override PartName="/ppt/diagrams/${kind}1.xml" ContentType="${DGM_CONTENT_TYPES[kind]}"/>`,
      )
    }
    const rid = (kind: keyof typeof DGM_REL_TYPES) => byType.get(DGM_REL_TYPES[kind])!.id
    const xml = frame(opened).anchor.originalXml
    expect(xml).toContain(
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">' +
        '<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" ' +
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
        `r:dm="${rid('data')}" r:lo="${rid('layout')}" r:qs="${rid('quickStyle')}" r:cs="${rid('colors')}"/>`,
    )
    expect(xml).toContain(
      '<p:xfrm><a:off x="914400" y="914400"/><a:ext cx="6096000" cy="1828800"/></p:xfrm>',
    )
    // the data part names the drawing by the slide's relationship
    expect(text(opened, 'ppt/diagrams/data1.xml')).toContain(
      `<dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="${rid('drawing')}"`,
    )
  })

  it('the data part holds the semantic points alone: document, nodes, transitions, connections', () => {
    let n = 0
    const xml = buildDgmDataXml(['A & B', { text: 'C', children: [{ text: 'c1' }] }], {
      layout: 'basicProcess',
      newId: () => `{${++n}}`,
    })
    expect(xml).toBe(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
        '<dgm:ptLst>' +
        '<dgm:pt modelId="{1}" type="doc"><dgm:prSet loTypeId="urn:genoffice/officeart/layout/basicProcess" loCatId="process" qsTypeId="urn:genoffice/officeart/quickstyle/simple" qsCatId="simple" csTypeId="urn:genoffice/officeart/colors/accent1" csCatId="accent1"/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></dgm:t></dgm:pt>' +
        '<dgm:pt modelId="{2}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>A &amp; B</a:t></a:r></a:p></dgm:t></dgm:pt>' +
        '<dgm:pt modelId="{4}" type="parTrans" cxnId="{3}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></dgm:t></dgm:pt>' +
        '<dgm:pt modelId="{5}" type="sibTrans" cxnId="{3}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></dgm:t></dgm:pt>' +
        '<dgm:pt modelId="{6}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>C</a:t></a:r></a:p></dgm:t></dgm:pt>' +
        '<dgm:pt modelId="{8}" type="parTrans" cxnId="{7}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></dgm:t></dgm:pt>' +
        '<dgm:pt modelId="{9}" type="sibTrans" cxnId="{7}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></dgm:t></dgm:pt>' +
        '<dgm:pt modelId="{10}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>c1</a:t></a:r></a:p></dgm:t></dgm:pt>' +
        '<dgm:pt modelId="{12}" type="parTrans" cxnId="{11}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></dgm:t></dgm:pt>' +
        '<dgm:pt modelId="{13}" type="sibTrans" cxnId="{11}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></dgm:t></dgm:pt>' +
        '</dgm:ptLst><dgm:cxnLst>' +
        '<dgm:cxn modelId="{3}" srcId="{1}" destId="{2}" srcOrd="0" destOrd="0" parTransId="{4}" sibTransId="{5}"/>' +
        '<dgm:cxn modelId="{7}" srcId="{1}" destId="{6}" srcOrd="1" destOrd="0" parTransId="{8}" sibTransId="{9}"/>' +
        '<dgm:cxn modelId="{11}" srcId="{6}" destId="{10}" srcOrd="0" destOrd="0" parTransId="{12}" sibTransId="{13}"/>' +
        '</dgm:cxnLst><dgm:bg/><dgm:whole/></dgm:dataModel>',
    )
    expect(xml).not.toMatch(/type="pres"|presOf|presParOf/)
    expect(readDgmItems(xml)).toEqual([
      { text: 'A & B' },
      { text: 'C', children: [{ text: 'c1' }] },
    ])
  })

  it('the layout is a definition of our own under our own id, in the layout language', () => {
    const xml = buildDgmLayoutXml('basicProcess')
    expect(dgmLayoutId('basicProcess')).toBe('urn:genoffice/officeart/layout/basicProcess')
    expect(xml).toContain('<dgm:layoutDef ')
    expect(xml).toContain('uniqueId="urn:genoffice/officeart/layout/basicProcess"')
    expect(xml).not.toContain('microsoft')
    // a row of steps on the middle line of the frame, each a text shape, with a connector for
    // the sibling transition after it
    expect(xml).toContain(
      '<dgm:alg type="lin"><dgm:param type="nodeVertAlign" val="mid"/><dgm:param type="vertAlign" val="mid"/><dgm:param type="horzAlign" val="ctr"/></dgm:alg>',
    )
    expect(xml).toContain('<dgm:forEach name="steps" axis="ch" ptType="node">')
    expect(xml).toContain(
      '<dgm:layoutNode name="step" styleLbl="node1"><dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst><dgm:alg type="tx"/><dgm:shape type="roundRect" r:blip="">',
    )
    expect(xml).toContain('<dgm:forEach name="links" axis="followSib" ptType="sibTrans" cnt="1">')
    expect(xml).toContain(
      '<dgm:layoutNode name="link" styleLbl="sibTrans2D1"><dgm:alg type="conn">',
    )
    // a step is 0.6 as tall as wide, said on the step itself, as the arrow's thickness is on the arrow
    expect(xml).toContain(
      '<dgm:presOf axis="desOrSelf" ptType="node"/><dgm:constrLst><dgm:constr type="h" refType="w" fact="0.6"/><dgm:constr type="lMarg" refType="primFontSz" fact="0.3"/>',
    )
    expect(xml).not.toContain('type="h" for="ch"')
    // the space after a step is 0.4 of it; the arrow leaves 0.235 of the space at each end and is 0.62 of it thick
    expect(xml).toContain(
      '<dgm:constr type="w" for="ch" forName="link" refType="w" refFor="ch" refForName="step" fact="0.4"/>',
    )
    expect(xml).toContain(
      '<dgm:constr type="h" refType="w" fact="0.62"/><dgm:constr type="connDist"/><dgm:constr type="begPad" refType="connDist" fact="0.235"/><dgm:constr type="endPad" refType="connDist" fact="0.235"/>',
    )
    // every step starts at 65 pt, all at one size, and shrinks to fit rather than overflow
    expect(xml).toContain(
      '<dgm:constr type="primFontSz" for="ch" forName="step" op="equ" val="65"/>',
    )
    expect(xml).toContain('<dgm:rule type="primFontSz" val="5" fact="NaN" max="NaN"/>')
    expect(ownDgmLayout(xml)).toBe('basicProcess')
    // PowerPoint may number a definition's id when it saves
    expect(ownDgmLayout(xml.replace('basicProcess"', 'basicProcess#1"'))).toBe('basicProcess')
    expect(
      ownDgmLayout(
        '<dgm:layoutDef uniqueId="urn:microsoft.com/office/officeart/2005/8/layout/process1"/>',
      ),
    ).toBeNull()
    // the definition first written did not hold a step to a height: that is how it is told apart
    expect(ownDgmLayoutVersion(xml)).toBe(2)
    expect(ownDgmLayoutVersion(V1_LAYOUT)).toBe(1)
    // PowerPoint writes a definition back with its namespaces moved, not its content
    expect(
      ownDgmLayoutVersion(
        xml.replace(
          / r:blip=""/g,
          ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:blip=""',
        ),
      ),
    ).toBe(2)
  })

  it('quick style and colours carry a label per shape kind and take their colours from the theme', () => {
    const style = buildDgmQuickStyleXml()
    const colors = buildDgmColorsXml()
    for (const label of ['node1', 'sibTrans2D1']) {
      expect(style).toContain(`<dgm:styleLbl name="${label}">`)
      expect(colors).toContain(`<dgm:styleLbl name="${label}">`)
    }
    expect(colors).toContain(
      '<dgm:fillClrLst meth="repeat"><a:schemeClr val="accent1"/></dgm:fillClrLst>',
    )
    expect(
      colors +
        style +
        buildDgmDrawingXml(
          'basicProcess',
          buildDgmDataXml(THREE, { layout: 'basicProcess' }),
          6096000,
          1828800,
        ),
    ).not.toMatch(/srgbClr/)
  })

  it('the cached drawing is a row of steps with an arrow after each but the last', () => {
    let n = 0
    const data = buildDgmDataXml(THREE, { layout: 'basicProcess', newId: () => `{${++n}}` })
    const xml = buildDgmDrawingXml('basicProcess', data, 6096000, 1828800)
    const boxes = [
      ...xml.matchAll(
        /<dsp:sp modelId="([^"]+)">[\s\S]*?<a:off x="(\d+)" y="(\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/><\/a:xfrm><a:prstGeom prst="(\w+)"/g,
      ),
    ].map((m) => ({ id: m[1], x: +m[2]!, y: +m[3]!, cx: +m[4]!, cy: +m[5]!, prst: m[6] }))
    expect(boxes.map((b) => b.prst)).toEqual([
      'roundRect',
      'rightArrow',
      'roundRect',
      'rightArrow',
      'roundRect',
    ])
    // each shape is the picture of a point of the model: a node, or the transition after it
    expect(boxes.map((b) => b.id)).toEqual(['{2}', '{5}', '{6}', '{9}', '{10}'])
    const steps = boxes.filter((b) => b.prst === 'roundRect')
    // 3 steps and 2 spaces of 0.35 fill the width; a step is 0.6 as tall as wide, centred
    expect(steps[0]!.cx).toBe(Math.round(6096000 / 3.8))
    expect(steps[0]!.cy).toBe(Math.round((6096000 / 3.8) * 0.6))
    expect(steps[0]!.x).toBe(0)
    expect(steps[2]!.x + steps[2]!.cx).toBe(6096000)
    expect(steps[0]!.y).toBe(Math.round((1828800 - (6096000 / 3.8) * 0.6) / 2))
    for (const arrow of boxes.filter((b) => b.prst === 'rightArrow')) {
      const at = boxes.indexOf(arrow)
      expect(arrow.x).toBeGreaterThan(boxes[at - 1]!.x + boxes[at - 1]!.cx)
      expect(arrow.x + arrow.cx).toBeLessThan(boxes[at + 1]!.x)
    }
    expect(xml.match(/<a:t>[^<]*<\/a:t>/g)).toEqual([
      '<a:t>One</a:t>',
      '<a:t>Two</a:t>',
      '<a:t>Three</a:t>',
    ])
    // a frame too low for that keeps the proportions and centres the row
    const low = buildDgmDrawingXml('basicProcess', data, 6096000, 300000)
    const first = /<a:off x="(\d+)" y="(\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(low)!
    expect(+first[4]!).toBe(300000)
    expect(+first[3]!).toBe(500000)
    expect(+first[1]!).toBeGreaterThan(0)
    // one size for every step, smaller for longer text
    const sizes = (x: string) => [...new Set([...x.matchAll(/ sz="(\d+)"/g)].map((m) => +m[1]!))]
    const long = buildDgmDrawingXml(
      'basicProcess',
      buildDgmDataXml(['One', 'A considerably longer step name than the others have', 'Three'], {
        layout: 'basicProcess',
      }),
      6096000,
      1828800,
    )
    expect(sizes(xml)).toHaveLength(1)
    expect(sizes(long)).toHaveLength(1)
    expect(sizes(long)[0]!).toBeLessThan(sizes(xml)[0]!)
  })
})

describe('Basic Process as its definition states it', () => {
  const W = 10363200
  const H = 2743200
  const words = ['Research', 'Design', 'Build', 'Test', 'Launch', 'Review', 'Repeat']
  const drawn = (items: string[], cx: number, cy: number) => {
    const xml = buildDgmDrawingXml(
      'basicProcess',
      buildDgmDataXml(items, { layout: 'basicProcess' }),
      cx,
      cy,
    )
    const shapes = [
      ...xml.matchAll(
        /<a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/><\/a:xfrm><a:prstGeom prst="(\w+)"/g,
      ),
    ].map((m) => ({ x: +m[1]!, y: +m[2]!, cx: +m[3]!, cy: +m[4]!, prst: m[5]! }))
    const step = shapes.find((s) => s.prst === 'roundRect')!
    const arrow = shapes.find((s) => s.prst === 'rightArrow')
    return { xml, shapes, step, arrow, pt: Number(/ sz="(\d+)"/.exec(xml)![1]) / 100 }
  }

  // PowerPoint's own Basic Process: a step 0.6 as tall as wide, 0.4 of a step between two, and
  // in that space an arrow 0.212 of a step long and 0.248 of a step thick, all on the middle line
  it.each([1, 2, 3, 4, 5, 6, 7])('%i items in a wide frame keep those proportions', (n) => {
    const { shapes, step, arrow } = drawn(words.slice(0, n), W, H)
    const stepW = Math.min(W / (n + (n - 1) * 0.4), H / 0.6)
    expect(shapes.filter((s) => s.prst === 'roundRect')).toHaveLength(n)
    expect(shapes.filter((s) => s.prst === 'rightArrow')).toHaveLength(n - 1)
    expect(step.cx).toBe(Math.round(stepW))
    expect(step.cy).toBe(Math.round(stepW * 0.6))
    expect(step.y).toBe(Math.round((H - stepW * 0.6) / 2))
    // the row is centred: as far from the left edge as from the right
    const last = shapes.at(-1)!
    expect(Math.abs(shapes[0]!.x - (W - last.x - last.cx))).toBeLessThanOrEqual(1)
    if (!arrow) return
    expect(arrow.cx / step.cx).toBeCloseTo(0.212, 3)
    expect(arrow.cy / step.cx).toBeCloseTo(0.248, 3)
    expect(arrow.y + arrow.cy / 2).toBeCloseTo(H / 2, -1)
    // midway between the two steps it joins
    const next = shapes[2]!
    expect(arrow.x - (step.x + step.cx)).toBeCloseTo(next.x - (arrow.x + arrow.cx), -1)
  })

  it('the step sizes and font sizes the layout gives, by item count and frame', () => {
    const row = (n: number, cx: number, cy: number) => {
      const { step, arrow, pt } = drawn(words.slice(0, n), cx, cy)
      return [step.cx, step.cy, arrow?.cx ?? 0, arrow?.cy ?? 0, pt]
    }
    expect([1, 2, 3, 4, 5, 6, 7].map((n) => row(n, W, H))).toEqual([
      [4572000, 2743200, 0, 0, 65],
      [4318000, 2590800, 915416, 1070864, 65],
      [2727158, 1636295, 578157, 676335, 48],
      [1992923, 1195754, 422500, 494245, 35],
      [1570182, 942109, 332879, 389405, 27],
      [1295400, 777240, 274625, 321259, 22],
      [1102468, 661481, 233723, 273412, 19],
    ])
    // a tall narrow frame: the width decides, and the row sits half way down
    expect(row(3, 2743200, 5486400)).toEqual([721895, 433137, 153042, 179030, 12])
    expect(drawn(words.slice(0, 3), 2743200, 5486400).step.y).toBe(2526632)
    // a wide short frame: the height decides, and the row sits in the middle of the width
    expect(row(3, W, 914400)).toEqual([1524000, 914400, 323088, 377952, 26])
    expect(drawn(words.slice(0, 3), W, 914400).step.x).toBe(2286000)
  })

  it('the arrow has the shaft PowerPoint gives a connector, and the text its line spacing', () => {
    const { xml } = drawn(['One', 'Two'], W, H)
    expect(xml).toContain(
      '<a:prstGeom prst="rightArrow"><a:avLst><a:gd name="adj1" fmla="val 60000"/><a:gd name="adj2" fmla="val 50000"/></a:avLst></a:prstGeom>',
    )
    expect(xml).toContain(
      '<a:pPr algn="ctr"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:spcAft><a:spcPct val="35000"/></a:spcAft><a:buNone/></a:pPr>',
    )
  })
})

describe('the text of a step, sized as PowerPoint sizes it', () => {
  const W = 10363200
  const H = 2743200
  const sizes = (xml: string) => [
    ...new Set([...xml.matchAll(/<a:rPr[^>]* sz="(\d+)"/g)].map((m) => +m[1]! / 100)),
  ]
  const draw = (items: SmartArtItem[], cx: number, cy: number, bold = false) => {
    const data = buildDgmDataXml(items, { layout: 'basicProcess' })
    return buildDgmDrawingXml(
      'basicProcess',
      bold ? patchDgmDataText(data, { bold: true }) : data,
      cx,
      cy,
    )
  }

  // the sizes PowerPoint gave these diagrams when it laid them out from the definition
  it.each([
    ['three short words, at the largest size', THREE, W, H, false, 65],
    ['the same in bold', THREE, W, H, true, 65],
    ['five words', ['Research', 'Design', 'Build', 'Test', 'Launch'], W, H, false, 27],
    ['three short words in a tall narrow frame', THREE, 3657600, 5943600, false, 24],
    ['two words that share a step, in bold', ['One', 'Two', 'Last changed'], W, H, true, 43],
    [
      'a sentence that wraps, in bold',
      ['One', 'Two changed in the app', 'Three', 'Last changed'],
      W,
      H,
      true,
      24,
    ],
  ] as const)('%s', (_name, items, cx, cy, bold, pt) => {
    expect(sizes(draw([...items], cx, cy, bold))).toEqual([pt])
  })

  it('text in a face whose advances are not known here is sized by a rough advance', () => {
    const five = ['Research', 'Design', 'Build', 'Test', 'Launch']
    const data = buildDgmDataXml(five, { layout: 'basicProcess' })
    const pt = (dataXml: string, face?: string) =>
      sizes(buildDgmDrawingXml('basicProcess', dataXml, W, H, face ? { face } : {}))
    expect(pt(data)).toEqual([27])
    expect(pt(data, 'Calibri')).toEqual([27])
    expect(pt(data, 'Carlito')).toEqual([27])
    // the theme's face, or one picked for the diagram's text
    expect(pt(data, 'Verdana')).toEqual([25])
    expect(pt(patchDgmDataText(data, { fontFamily: 'Verdana' }), 'Calibri')).toEqual([25])
    expect(pt(patchDgmDataText(data, { fontFamily: 'Calibri' }), 'Verdana')).toEqual([27])
  })

  it('the text has the step less its round corners, with a margin of 0.3 of the size', () => {
    const xml = draw(THREE, W, H)
    // a corner radius of 0.1 of the height cuts 0.0293 of it off each side
    expect(xml).toContain(
      '<a:off x="0" y="553453"/><a:ext cx="2727158" cy="1636295"/></a:xfrm><a:prstGeom prst="roundRect">',
    )
    expect(xml).toContain(
      '<dsp:txXfrm><a:off x="47926" y="601379"/><a:ext cx="2631306" cy="1540443"/></dsp:txXfrm>',
    )
    expect(xml).toContain('lIns="247650" tIns="247650" rIns="247650" bIns="247650" anchor="ctr"')
  })

  it('second-level text is smaller, bulleted and set from the left under its parent', () => {
    const xml = draw(
      ['Plan', { text: 'Build', children: [{ text: 'Scope' }, { text: 'Budget' }] }, 'Ship'],
      W,
      H,
    )
    expect(sizes(xml)).toEqual([30, 23])
    const steps = xml.match(/<dsp:txBody>[\s\S]*?<\/dsp:txBody>/g)!
    const spacing = (after: number) =>
      '<a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef>' +
      `<a:spcAft><a:spcPct val="${after}"/></a:spcAft>`
    const bullet = (t: string) =>
      `<a:p><a:pPr marL="228600" lvl="1" indent="-228600" algn="l">${spacing(15000)}<a:buChar char="\u2022"/></a:pPr>` +
      `<a:r><a:rPr sz="2300"/><a:t>${t}</a:t></a:r></a:p>`
    expect(steps[1]).toBe(
      '<dsp:txBody><a:bodyPr wrap="square" lIns="114300" tIns="114300" rIns="114300" bIns="114300" anchor="t">' +
        '<a:noAutofit/></a:bodyPr><a:lstStyle/>' +
        `<a:p><a:pPr algn="l">${spacing(35000)}<a:buNone/></a:pPr><a:r><a:rPr sz="3000"/><a:t>Build</a:t></a:r></a:p>` +
        `${bullet('Scope')}${bullet('Budget')}</dsp:txBody>`,
    )
    // a step with no deeper text stays centred, at the size the fullest step allows
    expect(steps[0]).toContain('anchor="ctr"')
    expect(steps[0]).toContain(
      `<a:p><a:pPr algn="ctr">${spacing(35000)}<a:buNone/></a:pPr><a:r><a:rPr sz="3000"/><a:t>Plan</a:t></a:r></a:p>`,
    )
  })

  it('the bullet indent goes by the size of the second-level text, a third level twice as deep', () => {
    const nested = (cx: number) =>
      draw(['One', { text: 'Two', children: [{ text: 'a', children: [{ text: 'b' }] }] }], cx, cx)
    const indents = (xml: string) =>
      [...xml.matchAll(/marL="(\d+)" lvl="(\d)" indent="(-\d+)"/g)].map((m) =>
        m.slice(1).map(Number),
      )
    const big = nested(W)
    expect(sizes(big)).toEqual([48, 37])
    expect(indents(big)).toEqual([
      [285750, 1, -285750],
      [571500, 2, -285750],
    ])
    const small = nested(3048000)
    expect(sizes(small)).toEqual([14, 11])
    expect(indents(small)).toEqual([
      [57150, 1, -57150],
      [114300, 2, -57150],
    ])
  })
})

describe('a real diagram in the deck', () => {
  it('is read back as a diagram with its items, drawn from the data part at the frame size', async () => {
    const { opened } = await deck()
    const el = frame(opened)
    expect(el.diagram).toEqual({
      layout: 'basicProcess',
      items: [{ text: 'One' }, { text: 'Two' }, { text: 'Three' }],
      version: 2,
      drawn: text(opened, 'ppt/diagrams/drawing1.xml'),
      nodes: [0, 1, 2].map((i) => expect.objectContaining({ path: [i] })),
      ids: [expect.any(String), expect.any(String), expect.any(String)],
      accent: 1,
      colors: 'accent1',
      style: 'simple',
    })
    // three steps, each with the text box the parser reads beside it, and two arrows
    expect(el.previewShapes).toHaveLength(8)
    expect(previewTexts(el).filter(Boolean)).toEqual(THREE)

    const saved = await savePptx(opened)
    const again = await openPptx(saved)
    expect(frame(again).diagram?.items.map((i) => i.text)).toEqual(THREE)
    expect(frame(again).previewShapes).toHaveLength(8)
    // saving what was just read changes nothing
    const { read, names } = await unzip(saved)
    const second = await unzip(await savePptx(again))
    expect(second.names).toEqual(names)
    for (const name of names.filter((p) => p.startsWith('ppt/diagrams/') || p.includes('slide1')))
      expect(await second.read(name), name).toBe(await read(name))
  })

  it('a resized frame is laid out again in the app, and its cached drawing is rewritten on save', async () => {
    const { opened } = await deck()
    const el = frame(opened)
    const before = text(opened, 'ppt/diagrams/drawing1.xml')
    el.transform = { ...el.transform, offset: { ...FRAME, cx: 3048000, cy: 914400 } }
    el.dirtyTransform = true
    // a frame changed behind the engine's back is caught where the deck is consumed: here, the save
    const { read } = await unzip(await savePptx(opened))
    const drawing = await read('ppt/diagrams/drawing1.xml')
    // the archive holds what the file holds, and the model's shapes are those of the new frame
    expect(text(opened, 'ppt/diagrams/drawing1.xml')).toBe(drawing)
    expect(el.diagram?.drawn).toBe(drawing)
    expect(Math.max(...el.previewShapes!.map((s) => s.transform.offset.cx))).toBe(
      Math.round(3048000 / 3.8),
    )
    expect(drawing).not.toBe(before)
    expect(drawing).toBe(
      buildDgmDrawingXml('basicProcess', text(opened, 'ppt/diagrams/data1.xml'), 3048000, 914400),
    )
    const again = await openPptx(await savePptx(opened))
    const widths = frame(again).previewShapes!.map((s) => s.transform.offset.cx)
    expect(Math.max(...widths)).toBe(Math.round(3048000 / 3.8))
  })

  it('Convert takes the text box away and puts the diagram in its frame and z-order', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const box = addElement(slide, { kind: 'textbox', offset: FRAME })
    box.text!.paragraphs = ['Plan', 'Do', 'Check'].map((t) => ({ runs: [{ text: t }] }))
    box.dirty = true
    addElement(slide, { kind: 'rect', offset: { x: 0, y: 0, cx: 914400, cy: 914400 } })
    const at = opened.deck.slides[0]!.elements.findIndex((e) => e.id === box.id)

    const r = convertTextToDiagram(opened, 0, box.id, 'basicProcess')!
    const after = opened.deck.slides[0]!.elements
    expect(after[at]!.id).toBe(r.elementId)
    expect(after[at]).toMatchObject({ type: 'passthrough', kind: 'smartart' })
    expect(after[at]!.transform.offset).toEqual(FRAME)
    expect(after).toHaveLength(slide.elements.length)
    expect((after[at] as PassthroughElement).diagram?.items.map((i) => i.text)).toEqual([
      'Plan',
      'Do',
      'Check',
    ])
    // nothing to convert: no parts are left behind
    const empty = addElement(opened.deck.slides[0]!, { kind: 'textbox', offset: FRAME })
    expect(convertTextToDiagram(opened, 0, empty.id, 'basicProcess')).toBeNull()
    expect(parts(opened)).toHaveLength(5)
  })

  it('new items rewrite the data part and the drawing, keep the other parts, and survive a save', async () => {
    const { opened, id } = await deck()
    const kept = ['layout1', 'quickStyle1', 'colors1'].map((p) =>
      text(opened, `ppt/diagrams/${p}.xml`),
    )
    const relId = /relId="([^"]+)"/.exec(text(opened, 'ppt/diagrams/data1.xml'))![1]
    expect(setDiagramItems(opened, 0, id, THREE)).toBeNull()

    const r = setDiagramItems(opened, 0, id, [
      'One',
      'Changed',
      'Three',
      { text: 'Four', children: [{ text: 'detail' }] },
    ])!
    const el = frame(opened)
    expect(el.id).toBe(r.elementId)
    expect(el.diagram?.items).toEqual([
      { text: 'One' },
      { text: 'Changed' },
      { text: 'Three' },
      { text: 'Four', children: [{ text: 'detail' }] },
    ])
    expect(el.previewShapes).toHaveLength(11)
    expect(previewTexts(el).filter(Boolean)).toEqual(['One', 'Changed', 'Three', 'Four', 'detail'])
    expect(text(opened, 'ppt/diagrams/data1.xml')).toContain(`relId="${relId}"`)
    expect(text(opened, 'ppt/diagrams/drawing1.xml')).toContain('<a:t>Changed</a:t>')
    expect(
      ['layout1', 'quickStyle1', 'colors1'].map((p) => text(opened, `ppt/diagrams/${p}.xml`)),
    ).toEqual(kept)
    expect(parts(opened)).toHaveLength(5)

    const again = await openPptx(await savePptx(opened))
    expect(frame(again).diagram?.items.map((i) => i.text)).toEqual([
      'One',
      'Changed',
      'Three',
      'Four',
    ])
  })

  it('a diagram in a layout this app has no geometry for keeps the items it has', async () => {
    const { opened } = await deck()
    const layout = text(opened, 'ppt/diagrams/layout1.xml').replace(
      'urn:genoffice/officeart/layout/basicProcess',
      'urn:microsoft.com/office/officeart/2005/8/layout/radial9',
    )
    opened.archive.entries.set('ppt/diagrams/layout1.xml', Buffer.from(layout, 'utf8'))
    const reopened = await openPptx(await savePptx(opened))
    const el = frame(reopened)
    expect(el.diagram).toMatchObject({ layout: null, textOnly: true, cached: true })
    expect(setDiagramItems(reopened, 0, el.id, ['x'])).toBeNull()
    // and its parts are written back as they were, resized or not: its drawing is not ours to redo
    const before = await unzip(await savePptx(reopened))
    el.transform = { ...el.transform, offset: { ...FRAME, cx: 3048000 } }
    el.dirtyTransform = true
    const after = await unzip(await savePptx(reopened))
    for (const name of before.names.filter((n) => n.startsWith('ppt/diagrams/')))
      expect(await after.read(name), name).toBe(await before.read(name))
    expect(await after.read('ppt/slides/slide1.xml')).toContain('cx="3048000"')
  })

  it('a duplicated slide has diagram parts of its own', async () => {
    const { opened } = await deck()
    // resized just before, with no save between: the copy's drawing is the resized one
    const src = frame(opened)
    src.transform = { ...src.transform, offset: { ...FRAME, cx: 3048000 } }
    src.dirtyTransform = true
    duplicateSlide(opened, 0)
    expect(text(opened, 'ppt/diagrams/drawing2.xml')).toBe(
      buildDgmDrawingXml('basicProcess', text(opened, 'ppt/diagrams/data1.xml'), 3048000, FRAME.cy),
    )
    expect(text(opened, 'ppt/diagrams/drawing1.xml')).toBe(
      text(opened, 'ppt/diagrams/drawing2.xml'),
    )
    expect(parts(opened)).toHaveLength(10)
    const targets = (slide: string) =>
      [...opened.archive.readRels(slide).values()]
        .filter((r) => r.target.includes('diagrams/'))
        .map((r) => `${r.id} ${r.target}`)
        .sort()
    const [a, b] = [targets('ppt/slides/slide1.xml'), targets('ppt/slides/slide2.xml')]
    expect(a).toHaveLength(5)
    expect(b.map((t) => t.split(' ')[0])).toEqual(a.map((t) => t.split(' ')[0]))
    expect(b.map((t) => t.split(' ')[1])).toEqual(
      a.map((t) => t.split(' ')[1]!.replace('1.xml', '2.xml')),
    )
    for (const kind of ['data', 'layout', 'quickStyle', 'colors', 'drawing'] as const)
      expect(text(opened, '[Content_Types].xml')).toContain(
        `<Override PartName="/ppt/diagrams/${kind}2.xml" ContentType="${DGM_CONTENT_TYPES[kind]}"/>`,
      )
    // editing the copy leaves the original alone
    setDiagramItems(opened, 1, frame(opened, 1).id, ['Only'])
    expect(frame(opened, 0).diagram?.items.map((i) => i.text)).toEqual(THREE)
    expect(text(opened, 'ppt/diagrams/data1.xml')).toContain('<a:t>Two</a:t>')
    const again = await openPptx(await savePptx(opened))
    expect(frame(again, 1).diagram?.items.map((i) => i.text)).toEqual(['Only'])
    expect(frame(again, 0).diagram?.items.map((i) => i.text)).toEqual(THREE)
  })

  it('a pasted diagram has parts and relationships of its own, on the same slide and on another', async () => {
    const { opened, id } = await deck()
    const slide = opened.deck.slides[0]!
    const clip = copyElementData(
      opened,
      slide,
      slide.elements.find((e) => e.id === id)!,
    )
    expect(clip.rels.map((r) => r.type).sort()).toEqual(Object.values(DGM_REL_TYPES).sort())

    const same = pasteElements(opened, 0, [clip], { dx: 100, dy: 100 })!
    expect(parts(opened)).toHaveLength(10)
    const frames = same.slide.elements.filter(
      (e) => e.type === 'passthrough',
    ) as PassthroughElement[]
    expect(frames).toHaveLength(2)
    const rids = frames.map((f) =>
      /r:dm="([^"]+)" r:lo="([^"]+)" r:qs="([^"]+)" r:cs="([^"]+)"/
        .exec(f.anchor.originalXml)!
        .slice(1),
    )
    expect(new Set(rids.flat()).size).toBe(8)
    const rels = opened.archive.readRels('ppt/slides/slide1.xml')
    // the copy's data part names the copy's drawing relationship
    const dataPath = `ppt/diagrams/${rels.get(rids[1]![0]!)!.target.split('/').pop()}`
    const drawingRid = /relId="([^"]+)"/.exec(text(opened, dataPath))![1]!
    expect(dataPath).not.toBe('ppt/diagrams/data1.xml')
    expect(rels.get(drawingRid)?.type).toBe(DGM_REL_TYPES.drawing)
    expect(rels.get(drawingRid)?.target).not.toBe('../diagrams/drawing1.xml')
    setDiagramItems(opened, 0, frames[1]!.id, ['Copy'])
    expect(text(opened, 'ppt/diagrams/data1.xml')).toContain('<a:t>Two</a:t>')

    // another deck: the parts travel in the clipboard item
    const other = await openPptx(await createBlankPptx())
    const pasted = pasteElements(other, 0, [clip], { dx: 0, dy: 0 })!
    expect(parts(other)).toHaveLength(5)
    const landed = pasted.slide.elements.at(-1) as PassthroughElement
    expect(landed.diagram?.items.map((i) => i.text)).toEqual(THREE)
    const reopened = await openPptx(await savePptx(other))
    expect(frame(reopened).previewShapes).toHaveLength(8)
    const otherRels = reopened.archive.readRels('ppt/slides/slide1.xml')
    const otherData = [...otherRels.values()].find((r) => r.type === DGM_REL_TYPES.data)!
    const otherDrawing = /relId="([^"]+)"/.exec(
      text(reopened, `ppt/diagrams/${otherData.target.split('/').pop()}`),
    )![1]!
    expect(otherRels.get(otherDrawing)?.type).toBe(DGM_REL_TYPES.drawing)
  })

  it('a deleted diagram takes its five parts, relationships and content types with it', async () => {
    const { opened, id } = await deck()
    const slide = opened.deck.slides[0]!
    const relsBefore = text(opened, 'ppt/slides/_rels/slide1.xml.rels')
    expect(deleteElement(opened, slide, id)).toBe(true)
    expect(parts(opened)).toEqual([])
    expect(text(opened, 'ppt/slides/_rels/slide1.xml.rels')).not.toContain('diagram')
    expect(relsBefore).toContain('diagramDrawing')
    expect(text(opened, '[Content_Types].xml')).not.toContain('diagram')
    const { names } = await unzip(await savePptx(opened))
    expect(names.filter((n) => n.includes('diagram'))).toEqual([])
  })
})

describe('a file written with the first definition', () => {
  // as the app wrote it then: the first layout part, and the drawing of the first geometry
  async function oldDeck() {
    const { opened } = await deck()
    const data = text(opened, 'ppt/diagrams/data1.xml')
    const set = (part: string, xml: string) =>
      opened.archive.entries.set(`ppt/diagrams/${part}1.xml`, Buffer.from(xml, 'utf8'))
    set('layout', V1_LAYOUT)
    set('drawing', buildDgmDrawingXml('basicProcess', data, FRAME.cx, FRAME.cy, { version: 1 }))
    return savePptx(opened)
  }

  it('is drawn by its own geometry and written back untouched, byte for byte', async () => {
    const bytes = await oldDeck()
    const opened = await openPptx(bytes)
    const el = frame(opened)
    expect(el.diagram?.version).toBe(1)
    // the first geometry: 0.35 of a step between two
    expect(Math.max(...el.previewShapes!.map((s) => s.transform.offset.cx))).toBe(
      Math.round(FRAME.cx / 3.7),
    )
    const before = await unzip(bytes)
    const after = await unzip(await savePptx(opened))
    expect(after.names).toEqual(before.names)
    for (const name of before.names)
      expect(await after.read(name), name).toBe(await before.read(name))
  })

  it('a resize keeps the definition it has; an edit of its items brings it to the current one', async () => {
    const opened = await openPptx(await oldDeck())
    const el = frame(opened)
    el.transform = { ...el.transform, offset: { ...FRAME, cx: 3048000 } }
    el.dirtyTransform = true
    await savePptx(opened)
    expect(text(opened, 'ppt/diagrams/layout1.xml')).toBe(V1_LAYOUT)
    expect(text(opened, 'ppt/diagrams/drawing1.xml')).toBe(
      buildDgmDrawingXml(
        'basicProcess',
        text(opened, 'ppt/diagrams/data1.xml'),
        3048000,
        FRAME.cy,
        {
          version: 1,
        },
      ),
    )

    setDiagramItems(opened, 0, el.id, ['One', 'Two', 'Three', 'Four'])
    expect(text(opened, 'ppt/diagrams/layout1.xml')).toBe(buildDgmLayoutXml('basicProcess'))
    expect(frame(opened).diagram?.version).toBe(2)
    expect(text(opened, 'ppt/diagrams/drawing1.xml')).toBe(
      buildDgmDrawingXml('basicProcess', text(opened, 'ppt/diagrams/data1.xml'), 3048000, FRAME.cy),
    )
    const again = await openPptx(await savePptx(opened))
    expect(frame(again).diagram?.version).toBe(2)
    expect(Math.max(...frame(again).previewShapes!.map((s) => s.transform.offset.cx))).toBe(
      Math.round(3048000 / (4 + 3 * 0.4)),
    )
  })
})

describe('a file PowerPoint saved with a number after our ids', () => {
  const LAYOUT_ID = 'urn:genoffice/officeart/layout/basicProcess#3'
  const COLORS_ID = 'urn:genoffice/officeart/colors/accent1#1'
  const ids = (o: OpenedPptx) => ({
    layout: dgmPartId(text(o, 'ppt/diagrams/layout1.xml')),
    colors: dgmPartId(text(o, 'ppt/diagrams/colors1.xml')),
    lo: /\bloTypeId="([^"]+)"/.exec(text(o, 'ppt/diagrams/data1.xml'))?.[1],
    cs: /\bcsTypeId="([^"]+)"/.exec(text(o, 'ppt/diagrams/data1.xml'))?.[1],
  })
  const NUMBERED = { layout: LAYOUT_ID, colors: COLORS_ID, lo: LAYOUT_ID, cs: COLORS_ID }

  async function numberedDeck(layoutXml = buildDgmLayoutXml('basicProcess')) {
    const { opened } = await deck()
    const edit = (part: string, change: (xml: string) => string) =>
      opened.archive.entries.set(
        `ppt/diagrams/${part}1.xml`,
        Buffer.from(change(text(opened, `ppt/diagrams/${part}1.xml`)), 'utf8'),
      )
    edit('layout', () => layoutXml.replace('basicProcess"', 'basicProcess#3"'))
    edit('colors', (xml) => xml.replace('accent1"', 'accent1#1"'))
    edit('data', (xml) =>
      xml.replace('basicProcess"', 'basicProcess#3"').replace('accent1"', 'accent1#1"'),
    )
    const opened2 = await openPptx(await savePptx(opened))
    expect(ids(opened2)).toEqual(NUMBERED)
    return opened2
  }

  it('the id is read with or without the number', () => {
    expect(dgmBaseId(LAYOUT_ID)).toBe(dgmLayoutId('basicProcess'))
    expect(dgmBaseId('urn:microsoft.com/office/officeart/2005/8/layout/process1#12')).toBe(
      'urn:microsoft.com/office/officeart/2005/8/layout/process1',
    )
    expect(dgmBaseId(dgmLayoutId('basicProcess'))).toBe(dgmLayoutId('basicProcess'))
    expect(buildDgmLayoutXml('basicProcess', LAYOUT_ID)).toBe(
      buildDgmLayoutXml('basicProcess').replace('basicProcess"', 'basicProcess#3"'),
    )
  })

  it('is our diagram: its items, a resize, new items and a format pick, with the ids as the file has them', async () => {
    const opened = await numberedDeck()
    const el = frame(opened)
    expect(el.diagram).toMatchObject({ layout: 'basicProcess', version: 2 })
    expect(el.diagram?.items).toEqual(THREE.map((t) => ({ text: t })))
    const layoutBefore = text(opened, 'ppt/diagrams/layout1.xml')

    el.transform = { ...el.transform, offset: { ...FRAME, cx: 3048000 } }
    el.dirtyTransform = true
    await savePptx(opened)
    expect(text(opened, 'ppt/diagrams/drawing1.xml')).toBe(
      buildDgmDrawingXml(
        'basicProcess',
        text(opened, 'ppt/diagrams/data1.xml'),
        3048000,
        FRAME.cy,
        {
          colorsXml: text(opened, 'ppt/diagrams/colors1.xml'),
        },
      ),
    )

    expect(setDiagramItems(opened, 0, el.id, ['One', 'Two', 'Three', 'Four'])).not.toBeNull()
    expect(setDiagramFormat(opened, 0, el.id, { fill: '#1F7A4D', text: { bold: true } })).toBe(true)
    expect(ids(opened)).toEqual(NUMBERED)
    expect(text(opened, 'ppt/diagrams/layout1.xml')).toBe(layoutBefore)
    expect(text(opened, 'ppt/diagrams/colors1.xml')).toContain('<a:srgbClr val="1F7A4D"/>')

    const again = await openPptx(await savePptx(opened))
    expect(ids(again)).toEqual(NUMBERED)
    expect(frame(again).diagram?.items.map((i) => i.text)).toEqual(['One', 'Two', 'Three', 'Four'])
    expect(previewTexts(frame(again))).toEqual(['One', 'Two', 'Three', 'Four'])
  })

  it('untouched, it is written back byte for byte', async () => {
    const opened = await numberedDeck()
    const before = await unzip(await savePptx(opened))
    const after = await unzip(await savePptx(await openPptx(await savePptx(opened))))
    expect(after.names).toEqual(before.names)
    for (const name of before.names)
      expect(await after.read(name), name).toBe(await before.read(name))
  })

  it('a first definition brought to the current one keeps the id its part had', async () => {
    const opened = await numberedDeck(V1_LAYOUT)
    const el = frame(opened)
    expect(el.diagram?.version).toBe(1)
    expect(setDiagramItems(opened, 0, el.id, ['One', 'Two'])).not.toBeNull()
    expect(text(opened, 'ppt/diagrams/layout1.xml')).toBe(
      buildDgmLayoutXml('basicProcess', LAYOUT_ID),
    )
    expect(frame(opened).diagram?.version).toBe(2)
    expect(ids(opened)).toEqual(NUMBERED)
  })

  it('a data part written afresh names the parts by the ids they state', async () => {
    const opened = await numberedDeck()
    const data = text(opened, 'ppt/diagrams/data1.xml')
    // no point list to keep points from
    opened.archive.entries.set(
      'ppt/diagrams/data1.xml',
      Buffer.from(
        data.replace(/<dgm:ptLst>[\s\S]*<\/dgm:cxnLst>/, '<dgm:ptLst/><dgm:cxnLst/>'),
        'utf8',
      ),
    )
    expect(setDiagramItems(opened, 0, frame(opened).id, ['One', 'Two'])).not.toBeNull()
    expect(ids(opened)).toEqual(NUMBERED)
    expect(text(opened, 'ppt/diagrams/data1.xml')).toContain(
      'qsTypeId="urn:genoffice/officeart/quickstyle/simple"',
    )
    expect(readDgmItems(text(opened, 'ppt/diagrams/data1.xml')).map((i) => i.text)).toEqual([
      'One',
      'Two',
    ])
  })
})

describe('the face a diagram is measured in', () => {
  it("is the theme's minor face: the drawing follows a theme that changes it", async () => {
    const { opened } = await deck(['Research', 'Design', 'Build', 'Test', 'Launch'])
    const drawn = () =>
      buildDgmDrawingXml(
        'basicProcess',
        text(opened, 'ppt/diagrams/data1.xml'),
        FRAME.cx,
        FRAME.cy,
        {
          face: slideMinorFace(opened.archive, 'ppt/slides/slide1.xml'),
        },
      )
    expect(slideMinorFace(opened.archive, 'ppt/slides/slide1.xml')).toBe('Calibri')
    expect(text(opened, 'ppt/diagrams/drawing1.xml')).toBe(drawn())
    const before = text(opened, 'ppt/diagrams/drawing1.xml')

    const theme = opened.archive.resolveSlideChain('ppt/slides/slide1.xml').themePath!
    opened.archive.entries.set(
      theme,
      Buffer.from(
        text(opened, theme).replace(
          '<a:minorFont><a:latin typeface="Calibri"/>',
          '<a:minorFont><a:latin typeface="Verdana"/>',
        ),
        'utf8',
      ),
    )
    const again = await openPptx(await savePptx(opened))
    expect(slideMinorFace(again.archive, 'ppt/slides/slide1.xml')).toBe('Verdana')
    const after = text(again, 'ppt/diagrams/drawing1.xml')
    expect(after).not.toBe(before)
    expect(frame(again).diagram?.drawn).toBe(after)
    // what was read is what the sync writes: a second save changes nothing
    const entries = new Map(again.archive.entries)
    await savePptx(again)
    for (const [path, bytes] of again.archive.entries) expect(bytes, path).toBe(entries.get(path))
  })
})

describe('formatting a real diagram', () => {
  const dataOf = (o: OpenedPptx) => text(o, 'ppt/diagrams/data1.xml')
  const nodePoints = (xml: string) =>
    [...xml.matchAll(/<dgm:pt modelId="([^"]+)">[\s\S]*?<\/dgm:pt>/g)].map((m) => m[0])

  it('a fill and an outline colour go to the colours part, for every step', async () => {
    const { opened, id } = await deck()
    expect(setDiagramFormat(opened, 0, id, { fill: '#1F7A4D', lineColor: '#112233' })).toBe(true)
    // the element is the same one: nothing was reparsed
    expect(frame(opened).id).toBe(id)
    const colors = text(opened, 'ppt/diagrams/colors1.xml')
    expect(colors).toContain(
      '<dgm:styleLbl name="node1"><dgm:fillClrLst meth="repeat"><a:srgbClr val="1F7A4D"/></dgm:fillClrLst>' +
        '<dgm:linClrLst meth="repeat"><a:srgbClr val="112233"/></dgm:linClrLst>',
    )
    // the arrows keep theirs
    expect(colors).toContain(
      '<dgm:styleLbl name="sibTrans2D1"><dgm:fillClrLst meth="repeat"><a:schemeClr val="accent1"><a:tint val="60000"/></a:schemeClr></dgm:fillClrLst>',
    )
    const drawing = text(opened, 'ppt/diagrams/drawing1.xml')
    expect(
      drawing.match(
        /<a:solidFill><a:srgbClr val="1F7A4D"\/><\/a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="112233"\/>/g,
      ),
    ).toHaveLength(3)
    const steps = frame(opened).previewShapes!.filter(
      (s) => (s as TextElement).presetGeometry === 'roundRect',
    ) as TextElement[]
    expect(steps).toHaveLength(3)
    for (const step of steps) expect(JSON.stringify(step.fill)).toContain('1F7A4D')
    // the same pick again changes nothing
    expect(setDiagramFormat(opened, 0, id, { fill: '#1F7A4D' })).toBe(false)
    const again = await openPptx(await savePptx(opened))
    const reread = frame(again).previewShapes!.find(
      (s) => (s as TextElement).presetGeometry === 'roundRect',
    ) as TextElement
    expect(JSON.stringify(reread.fill)).toContain('1F7A4D')
  })

  it('a font pick goes to the runs of every node point, and the drawing takes it with its own size', async () => {
    const { opened, id } = await deck(['One', { text: 'Two', children: [{ text: 'detail' }] }])
    expect(
      setDiagramFormat(opened, 0, id, {
        text: { bold: true, italic: true, color: '#FFCC00', fontFamily: 'Georgia' },
      }),
    ).toBe(true)
    const points = nodePoints(dataOf(opened))
    expect(points).toHaveLength(3)
    for (const pt of points)
      expect(pt).toContain(
        '<a:r><a:rPr b="1" i="1"><a:solidFill><a:srgbClr val="FFCC00"/></a:solidFill><a:latin typeface="Georgia"/></a:rPr><a:t>',
      )
    // transitions and the document point have no text to format
    expect(dataOf(opened).match(/<a:rPr b="1"/g)).toHaveLength(3)
    expect(text(opened, 'ppt/diagrams/drawing1.xml')).toMatch(
      /<a:r><a:rPr b="1" i="1" sz="\d+"><a:solidFill><a:srgbClr val="FFCC00"\/><\/a:solidFill><a:latin typeface="Georgia"\/><\/a:rPr><a:t>One<\/a:t>/,
    )
    const run = (
      frame(opened).previewShapes!.find((s) =>
        (s as TextElement).text?.paragraphs.some((p) => p.runs.some((r) => r.text === 'One')),
      ) as TextElement
    ).text!.paragraphs[0]!.runs[0]!
    expect(run).toMatchObject({ bold: true, italic: true, color: '#FFCC00', fontFamily: 'Georgia' })
    // a second pick changes what it names and leaves the rest
    setDiagramFormat(opened, 0, id, { text: { bold: false, underline: true, color: '#000000' } })
    expect(nodePoints(dataOf(opened))[0]).toContain(
      '<a:rPr i="1" b="0" u="sng"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Georgia"/></a:rPr>',
    )
    // the parts still validate
    expect(await validatePptxParts(await savePptx(opened))).toEqual([])
  })

  it('new items keep the points of the items that stay: their ids, their look, and what presents them', async () => {
    const { opened, id } = await deck()
    setDiagramFormat(opened, 0, id, { text: { bold: true } })
    // as another application leaves the part: presentation points, and a look of its own on one node
    const formatted = dataOf(opened)
      .replace(
        '<a:rPr b="1"/><a:t>Two',
        '<a:rPr b="1" i="1"><a:highlight><a:srgbClr val="FFFF00"/></a:highlight></a:rPr><a:t>Two',
      )
      .replace(
        /<dgm:pt modelId="([^"]+)"><dgm:prSet\/>/,
        '<dgm:pt modelId="$1"><dgm:prSet custScaleX="120000"/>',
      )
    const ids = nodePoints(formatted).map((pt) => /modelId="([^"]+)"/.exec(pt)![1]!)
    const pres = ids
      .map(
        (nodeId, i) =>
          `<dgm:pt modelId="{PRES-${i}}" type="pres"><dgm:prSet presAssocID="${nodeId}" presName="step" presStyleLbl="node1" presStyleIdx="${i}" presStyleCnt="3"/><dgm:spPr><a:solidFill><a:srgbClr val="00FF0${i}"/></a:solidFill></dgm:spPr></dgm:pt>`,
      )
      .join('')
    const presCxns = ids
      .map(
        (nodeId, i) =>
          `<dgm:cxn modelId="{PC-${i}}" type="presOf" srcId="${nodeId}" destId="{PRES-${i}}" srcOrd="0" destOrd="0" presId="x"/>`,
      )
      .join('')
    opened.archive.entries.set(
      'ppt/diagrams/data1.xml',
      Buffer.from(
        formatted
          .replace('</dgm:ptLst>', `${pres}</dgm:ptLst>`)
          .replace('</dgm:cxnLst>', `${presCxns}</dgm:cxnLst>`),
        'utf8',
      ),
    )
    const before = dataOf(opened)
    const tail = before.slice(before.indexOf('</dgm:cxnLst>'))

    // the first stays as it is, the second gets new text, the third goes, nothing is added
    setDiagramItems(opened, 0, frame(opened).id, ['One', 'Second'])
    const after = dataOf(opened)
    const kept = nodePoints(after)
    expect(kept.map((pt) => /modelId="([^"]+)"/.exec(pt)![1])).toEqual(ids.slice(0, 2))
    expect(kept[0]).toBe(nodePoints(before)[0])
    expect(kept[0]).toContain('custScaleX="120000"')
    expect(kept[1]).toContain(
      '<a:r><a:rPr b="1" i="1"><a:highlight><a:srgbClr val="FFFF00"/></a:highlight></a:rPr><a:t>Second</a:t></a:r>',
    )
    // their transitions and connections are the ones they had
    for (const cxn of before.match(/<dgm:cxn modelId="[^"]+" srcId[^>]*\/>/g)!.slice(0, 2))
      expect(after).toContain(cxn)
    // what presents a point that stays, stays; what presented the one that went, goes
    expect(after).toContain('{PRES-0}')
    expect(after).toContain('{PRES-1}')
    expect(after).not.toContain('{PRES-2}')
    expect(after).not.toContain('{PC-2}')
    expect(after).not.toContain(ids[2])
    expect(after.slice(after.indexOf('</dgm:cxnLst>'))).toBe(tail)

    // an item added past the old ones is a new point with the look of the first
    setDiagramItems(opened, 0, frame(opened).id, ['One', 'Second', 'Third'])
    const grown = nodePoints(dataOf(opened))
    expect(grown.slice(0, 2)).toEqual(kept)
    expect(grown[2]).toContain('<a:r><a:rPr b="1"/><a:t>Third</a:t></a:r>')
    expect(readDgmItems(dataOf(opened)).map((i) => i.text)).toEqual(['One', 'Second', 'Third'])
  })
})
