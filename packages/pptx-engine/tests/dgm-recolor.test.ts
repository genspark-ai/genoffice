import { describe, expect, it } from 'vitest'
import { validatePptx as validatePptxParts } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import { dgmRecolorsPictures, recolorDgmPictures, withDgmRecolorFlag } from '../src/dgm-recolor'
import {
  addDiagram,
  convertDiagramToShapes,
  createBlankPptx,
  editDiagramNode,
  openPptx,
  resetDiagram,
  savePptx,
  setDiagramColors,
  setDiagramLayout,
  setDiagramPicture,
  setDiagramRecolorPictures,
  solidPng,
  type GroupElement,
  type OpenedPptx,
  type PassthroughElement,
} from '../src/index'
import { DATA, LAYOUT, OFFICE_LAYOUT } from './dgm-foreign-fixture'

const DRAWING = 'ppt/diagrams/drawing1.xml'
const BOX = { x: 2032000, y: 719666, cx: 8128000, cy: 5418667 }
const picture = { bytes: solidPng(90, 30, [200, 40, 40]), ext: 'png' as const }
const frame = (opened: OpenedPptx): PassthroughElement =>
  opened.deck.slides[0]!.elements.at(-1) as PassthroughElement

// what PowerPoint writes in a picture's blip for a diagram coloured in accent 1
const tones = (accent: string): string =>
  `<a:duotone><a:schemeClr val="${accent}"><a:hueOff val="0"/><a:satOff val="0"/><a:lumOff val="0"/><a:alphaOff val="0"/><a:shade val="20000"/><a:satMod val="200000"/></a:schemeClr>` +
  `<a:schemeClr val="${accent}"><a:hueOff val="0"/><a:satOff val="0"/><a:lumOff val="0"/><a:alphaOff val="0"/><a:tint val="12000"/><a:satMod val="190000"/></a:schemeClr></a:duotone>`
const FLAG =
  '<a:ext uri="{C62137D5-CB1D-491B-B009-E17868A290BF}"><dgm14:recolorImg xmlns:dgm14="http://schemas.microsoft.com/office/drawing/2010/diagram" val="1"/></a:ext>'

const blips = (xml: string): string[] =>
  xml.match(/<a:blip\b[^>]*?(?:\/>|>[\s\S]*?<\/a:blip>)/g) ?? []
const duotones = (xml: string): string[] => xml.match(/<a:duotone>[\s\S]*?<\/a:duotone>/g) ?? []

async function pictureList(filled: number[] = [0, 2]) {
  const opened = await openPptx(await createBlankPptx())
  const added = addDiagram(opened, 0, {
    layout: 'verticalPictureAccentList',
    items: ['One', 'Two', 'Three'],
    offset: BOX,
  })!
  for (const i of filled) setDiagramPicture(opened, 0, added.elementId, [i], picture)
  const data = () => opened.archive.readText(DATA)!
  const drawing = () => opened.archive.readText(DRAWING)!
  return { opened, id: added.elementId, data, drawing }
}

describe('Recolor Pictures in SmartArt Graphic', () => {
  it('on: the flag after the model’s own extension, and a duotone of the shape’s accent in every blip of both parts', async () => {
    const d = await pictureList()
    const before = { data: d.data(), drawing: d.drawing() }
    expect(frame(d.opened).diagram?.recolor).toBeUndefined()
    expect(setDiagramRecolorPictures(d.opened, 0, d.id, true)).not.toBeNull()
    expect(d.data()).toMatch(
      new RegExp(
        `<dsp:dataModelExt [^>]*/></a:ext>${FLAG.replace(/[{}]/g, '\\$&')}</dgm:extLst></dgm:dataModel>$`,
      ),
    )
    for (const part of [d.data(), d.drawing()]) {
      expect(blips(part)).toHaveLength(2)
      for (const blip of blips(part))
        expect(blip).toMatch(
          new RegExp(`^<a:blip [^>]*r:embed="rId\\d+">${tones('accent1')}</a:blip>$`),
        )
    }
    expect(frame(d.opened).diagram?.recolor).toBe(true)
    expect(setDiagramRecolorPictures(d.opened, 0, d.id, true)).toBeNull()
    // the colours part is not touched
    expect(await validatePptxParts(Buffer.from(await savePptx(d.opened)))).toEqual([])

    // off: both parts as they were
    expect(setDiagramRecolorPictures(d.opened, 0, d.id, false)).not.toBeNull()
    // (the points that present the items are written again, under new ids)
    const ids = (xml: string): string => xml.replace(/\{[0-9A-F-]{36}\}/g, '{}')
    expect(ids(d.data())).toBe(ids(before.data))
    expect(ids(d.drawing())).toBe(ids(before.drawing))
    expect(frame(d.opened).diagram?.recolor).toBeUndefined()
  })

  it('is refused for a diagram with no picture', async () => {
    const d = await pictureList([])
    expect(setDiagramRecolorPictures(d.opened, 0, d.id, true)).toBeNull()
    expect(d.data()).not.toContain('recolorImg')
  })

  it('the picture is drawn in the two tones', async () => {
    const d = await pictureList([1])
    const fills = () =>
      (frame(d.opened).previewShapes ?? [])
        .flatMap((s) => (s.type === 'group' ? (s as GroupElement).children : [s]))
        .map((s) => (s as unknown as { fill?: { type: string } }).fill)
        .filter((f) => f?.type === 'image')
    expect(fills()).toHaveLength(1)
    expect(fills()[0]).not.toHaveProperty('duotone')
    setDiagramRecolorPictures(d.opened, 0, d.id, true)
    const [dark, light] = (fills()[0] as unknown as { duotone: [string, string] }).duotone
    expect(dark).toMatch(/^#[0-9a-f]{6}$/i)
    expect(light).not.toBe(dark)
  })

  it('follows Change Colors, a picture put in later, and the items as they move', async () => {
    const d = await pictureList([0])
    setDiagramRecolorPictures(d.opened, 0, d.id, true)
    expect(setDiagramColors(d.opened, 0, d.id, 'accent3')).not.toBeNull()
    expect(duotones(d.data())).toEqual([tones('accent3')])
    expect(duotones(d.drawing())).toEqual([tones('accent3')])

    // a picture put in while it is on is recoloured too
    setDiagramPicture(d.opened, 0, d.id, [1], picture)
    setDiagramPicture(d.opened, 0, d.id, [2], picture)
    expect(duotones(d.data())).toEqual([tones('accent3'), tones('accent3'), tones('accent3')])
    // Colorful fills every picture place from its first accent
    setDiagramColors(d.opened, 0, d.id, 'colorful')
    const accents = duotones(d.data()).map((t) => /val="(accent\d)"/.exec(t)![1])
    expect(accents).toEqual(['accent2', 'accent2', 'accent2'])
    expect(duotones(d.drawing())).toEqual(duotones(d.data()))

    // a picture replaced or moved with its item is still recoloured, one taken out leaves none behind
    expect(editDiagramNode(d.opened, 0, d.id, 'moveAfter', [0])).not.toBeNull()
    expect(editDiagramNode(d.opened, 0, d.id, 'setText', [0], { text: 'Other' })).not.toBeNull()
    expect(duotones(d.data()).map((t) => /val="(accent\d)"/.exec(t)![1])).toEqual(accents)
    setDiagramPicture(d.opened, 0, d.id, [2], null)
    expect(duotones(d.data())).toHaveLength(2)
    expect(blips(d.drawing()).every((b) => b.includes('<a:duotone>'))).toBe(true)
    expect(frame(d.opened).diagram?.recolor).toBe(true)
  })

  it('stays through another layout and Reset Graphic, and goes into the shapes on Convert', async () => {
    const d = await pictureList([0])
    setDiagramRecolorPictures(d.opened, 0, d.id, true)
    expect(setDiagramLayout(d.opened, 0, d.id, 'continuousPictureList')).not.toBeNull()
    expect(dgmRecolorsPictures(d.data())).toBe(true)
    expect(duotones(d.data())).toEqual([tones('accent1')])
    setDiagramColors(d.opened, 0, d.id, 'accent2')
    resetDiagram(d.opened, 0, d.id)
    expect(dgmRecolorsPictures(d.data())).toBe(true)
    expect(duotones(d.drawing())).toHaveLength(1)
    const r = convertDiagramToShapes(d.opened, 0, d.id)!
    const bytes = Buffer.from(await savePptx(d.opened))
    expect(await validatePptxParts(bytes)).toEqual([])
    const again = await openPptx(bytes)
    expect(r.elementId).toBeTruthy()
    expect(again.archive.readText('ppt/slides/slide1.xml')).toContain('<a:duotone>')
  })

  it('a file PowerPoint saved with it on keeps the flag and the tones through other edits', async () => {
    const made = await pictureList([1])
    setDiagramRecolorPictures(made.opened, 0, made.id, true)
    for (const part of [DATA, LAYOUT])
      made.opened.archive.entries.set(
        part,
        Buffer.from(
          made.opened.archive
            .readText(part)!
            .split('urn:genoffice/officeart/layout/verticalPictureAccentList')
            .join(`${OFFICE_LAYOUT}vList3`),
        ),
      )
    const opened = await openPptx(Buffer.from(await savePptx(made.opened)))
    const el = frame(opened)
    expect(el.diagram).toMatchObject({ foreign: true, recolor: true })
    const data = () => opened.archive.readText(DATA)!
    expect(editDiagramNode(opened, 0, el.id, 'setText', [0], { text: 'First' })).not.toBeNull()
    expect(editDiagramNode(opened, 0, el.id, 'addAfter', [2], { text: 'Four' })).not.toBeNull()
    expect(data()).toContain(FLAG)
    expect(duotones(data())).toEqual([tones('accent1')])
    expect(duotones(opened.archive.readText(DRAWING)!)).toEqual([tones('accent1')])
    const again = await openPptx(Buffer.from(await savePptx(opened)))
    expect(frame(again).diagram?.recolor).toBe(true)
    expect(await validatePptxParts(Buffer.from(await savePptx(again)))).toEqual([])
  })
})

describe('the parts of the data model the option writes', () => {
  const model = (ext: string) =>
    `<dgm:dataModel><dgm:ptLst><dgm:pt modelId="D" type="doc"><dgm:extLst><a:ext uri="x"/></dgm:extLst></dgm:pt>` +
    `<dgm:pt modelId="P" type="pres"><dgm:prSet presAssocID="N" presName="photo" presStyleLbl="fgImgPlace1" presStyleIdx="1" presStyleCnt="3"/>` +
    `<dgm:spPr><a:blipFill><a:blip r:embed="rId1"><a:extLst><a:ext uri="y"/></a:extLst></a:blip><a:stretch/></a:blipFill></dgm:spPr></dgm:pt>` +
    `</dgm:ptLst><dgm:cxnLst/><dgm:bg/><dgm:whole/>${ext}</dgm:dataModel>`

  it('makes the extension list when the model has none, and leaves a point’s own alone', () => {
    const on = withDgmRecolorFlag(model(''), true)
    expect(on).toBe(model(`<dgm:extLst>${FLAG}</dgm:extLst>`))
    expect(dgmRecolorsPictures(on)).toBe(true)
    expect(withDgmRecolorFlag(on, false)).toBe(model(''))
    expect(withDgmRecolorFlag(on, true)).toBe(on)
  })

  it('takes the colour of the shape’s place in the list, and keeps what else the blip holds', () => {
    const colors =
      '<dgm:colorsDef><dgm:styleLbl name="fgImgPlace1"><dgm:fillClrLst meth="repeat">' +
      '<a:schemeClr val="accent2"><a:tint val="50000"/></a:schemeClr><a:schemeClr val="accent3"><a:tint val="50000"/></a:schemeClr>' +
      '</dgm:fillClrLst></dgm:styleLbl></dgm:colorsDef>'
    const on = recolorDgmPictures(model(''), colors, true)
    expect(on).toContain(
      `<a:blip r:embed="rId1">${tones('accent3')}<a:extLst><a:ext uri="y"/></a:extLst></a:blip>`,
    )
    expect(recolorDgmPictures(on, colors, true)).toBe(on)
    expect(recolorDgmPictures(on, null, false)).toBe(model(''))
    // with no colours part at hand: the first accent
    expect(recolorDgmPictures(model(''), null, true)).toContain(tones('accent1'))
  })
})
