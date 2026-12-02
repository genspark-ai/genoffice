/**
 * A deck with a diagram as another application writes one, built from one of this app's:
 * a layout part under that application's id (a stub, no definition of anyone's), a
 * presentation point for every node, and a drawing whose shapes are named after those
 * points and stand a little off where this app would put them.
 */
import {
  addDiagram,
  createBlankPptx,
  openPptx,
  savePptx,
  type DgmLayoutKey,
  type SmartArtItem,
} from '../src/index'

export const OFFICE_LAYOUT = 'urn:microsoft.com/office/officeart/2005/8/layout/'
export const DATA = 'ppt/diagrams/data1.xml'
export const DRAWING = 'ppt/diagrams/drawing1.xml'
export const LAYOUT = 'ppt/diagrams/layout1.xml'
export const COLORS = 'ppt/diagrams/colors1.xml'
export const FRAME = { x: 914400, y: 2057400, cx: 10363200, cy: 2743200 }

const presId = (i: number): string => `{AAAAAAAA-0000-4000-8000-${String(i).padStart(12, '0')}}`

export interface ForeignOptions {
  /** the layout's name under the other application's namespace, e.g. `process1` */
  officeName: string
  /** node texts to turn into empty placeholders (`phldr="1"`) */
  placeholders?: string[]
  /** a colours part to stand in for this app's */
  colorsXml?: string
}

export async function foreignDiagramDeck(
  layout: DgmLayoutKey,
  items: SmartArtItem[],
  opts: ForeignOptions,
): Promise<Buffer> {
  const opened = await openPptx(await createBlankPptx())
  addDiagram(opened, 0, { layout, items, offset: FRAME })
  const { archive } = opened
  const id = OFFICE_LAYOUT + opts.officeName
  let data = archive.readText(DATA)!
  let drawing = archive.readText(DRAWING)!
  const nodes = [...data.matchAll(/<dgm:pt modelId="([^"]+)"><dgm:prSet\/>/g)].map((m) => m[1]!)
  const pres = nodes
    .map(
      (node, i) =>
        `<dgm:pt modelId="${presId(i)}" type="pres"><dgm:prSet presAssocID="${node}" presName="node" presStyleLbl="node1" presStyleIdx="${i}" presStyleCnt="${nodes.length}"/><dgm:spPr/></dgm:pt>`,
    )
    .join('')
  const presOf = nodes
    .map(
      (node, i) =>
        `<dgm:cxn modelId="{BBBBBBBB-0000-4000-8000-${String(i).padStart(12, '0')}}" type="presOf" srcId="${node}" destId="${presId(i)}" srcOrd="0" destOrd="0" presId="${id}"/>`,
    )
    .join('')
  data = data
    .replace(/loTypeId="[^"]*"/, `loTypeId="${id}"`)
    .replace('</dgm:ptLst>', `${pres}</dgm:ptLst>`)
    .replace('</dgm:cxnLst>', `${presOf}</dgm:cxnLst>`)
  for (const text of opts.placeholders ?? []) {
    data = data.replace(
      new RegExp(
        `<dgm:prSet/>(<dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p>)<a:r><a:rPr/><a:t>${text}</a:t></a:r>`,
      ),
      '<dgm:prSet phldrT="[Text]" phldr="1"/>$1',
    )
    drawing = drawing.replace(`<a:t>${text}</a:t>`, '<a:t></a:t>')
  }
  nodes.forEach((node, i) => {
    drawing = drawing.replaceAll(`modelId="${node}"`, `modelId="${presId(i)}"`)
  })
  // a shape a unit off: not the drawing this app writes for these parts
  drawing = drawing.replace(/<a:off x="(\d+)"/, (_m, x: string) => `<a:off x="${Number(x) + 1}"`)
  archive.entries.set(DATA, Buffer.from(data, 'utf8'))
  archive.entries.set(DRAWING, Buffer.from(drawing, 'utf8'))
  archive.entries.set(
    LAYOUT,
    Buffer.from(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        `<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uniqueId="${id}">` +
        '<dgm:title val=""/><dgm:desc val=""/><dgm:catLst><dgm:cat type="list" pri="1000"/></dgm:catLst>' +
        '<dgm:layoutNode name="stub"><dgm:alg type="sp"/><dgm:shape><dgm:adjLst/></dgm:shape><dgm:presOf/><dgm:constrLst/><dgm:ruleLst/></dgm:layoutNode></dgm:layoutDef>',
      'utf8',
    ),
  )
  if (opts.colorsXml) archive.entries.set(COLORS, Buffer.from(opts.colorsXml, 'utf8'))
  // saved as the archive stands: the model of the diagram is not brought up to it
  for (const slide of opened.deck.slides)
    for (const el of slide.elements) if (el.type === 'passthrough') delete el.diagram
  return Buffer.from(await savePptx(opened))
}
