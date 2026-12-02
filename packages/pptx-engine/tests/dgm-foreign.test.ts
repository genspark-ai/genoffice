import { describe, expect, it } from 'vitest'
import { validatePptx as validatePptxParts } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import {
  clearFilledPlaceholders,
  hasUndrawnLook,
  officeDgmLayout,
  patchDgmDrawingText,
  setDgmNodeTexts,
} from '../src/dgm-foreign'
import { diagramParts, diagramTextEditMode } from '../src/dgm-foreign-edit'
import { paletteDrawing } from '../src/dgm-palette'
import {
  buildDgmColorsXml,
  convertDiagramToShapes,
  convertDiagramToText,
  editDiagramNode,
  openPptx,
  ownDgmLayout,
  readDgmItems,
  resetDiagram,
  savePptx,
  setDiagramAccent,
  setDiagramFormat,
  setDiagramItems,
  setDiagramLayout,
  setDiagramNodeFormat,
  syncDiagramFrames,
  type GroupElement,
  type OpenedPptx,
  type PassthroughElement,
  type SmartArtItem,
  type TextElement,
} from '../src/index'
import {
  COLORS,
  DATA,
  DRAWING,
  foreignDiagramDeck,
  LAYOUT,
  OFFICE_LAYOUT,
} from './dgm-foreign-fixture'

const NESTED: SmartArtItem[] = [
  { text: 'One', children: [{ text: 'A' }, { text: 'B' }] },
  'Two',
  'Three',
]

const frame = (opened: OpenedPptx) =>
  opened.deck.slides[0]!.elements.find(
    (e) => e.type === 'passthrough' && e.kind === 'smartart',
  ) as PassthroughElement

const shown = (el: PassthroughElement): string[] =>
  ((el.previewShapes ?? []) as TextElement[])
    .flatMap((s) => s.text?.paragraphs ?? [])
    .map((p) => p.runs.map((r) => r.text).join(''))
    .filter(Boolean)

const parts = (opened: OpenedPptx): Record<string, string> =>
  Object.fromEntries(
    [...opened.archive.entries.keys()]
      .filter((k) => k.startsWith('ppt/diagrams/') || k.startsWith('ppt/slides/'))
      .map((k) => [k, opened.archive.readText(k)!]),
  )

const known = () =>
  foreignDiagramDeck('basicProcess', ['One', 'Two', 'Three'], { officeName: 'process1' })
const other = (items: SmartArtItem[] = ['One', 'Two', 'Three']) =>
  foreignDiagramDeck('verticalBulletList', items, { officeName: 'radial9' })

describe("which of this app's layouts another application's is", () => {
  it('goes by the id, with or without the number a save adds', () => {
    expect(officeDgmLayout(`${OFFICE_LAYOUT}process1`)).toBe('basicProcess')
    expect(officeDgmLayout(`${OFFICE_LAYOUT}orgChart1#3`)).toBe('organizationChart')
    expect(officeDgmLayout(`${OFFICE_LAYOUT}radial9`)).toBeNull()
    // the ids of PowerPoint's own Radial List and its three picture lists
    expect(
      ['radial2', 'vList3', 'hList7', 'bList2'].map((name) =>
        officeDgmLayout(`${OFFICE_LAYOUT}${name}`),
      ),
    ).toEqual([
      'radialList',
      'verticalPictureAccentList',
      'continuousPictureList',
      'bendingPictureAccentList',
    ])
    expect(officeDgmLayout('urn:other/layout/process1')).toBeNull()
    expect(officeDgmLayout(undefined)).toBeNull()
  })
})

describe('a diagram of another application in a layout this app has', () => {
  it('is shown from its own drawing and saved as it came until it is edited', async () => {
    const opened = await openPptx(await known())
    const before = parts(opened)
    const el = frame(opened)
    expect(el.diagram).toMatchObject({ layout: 'basicProcess', foreign: true, cached: true })
    expect(el.diagram!.items).toEqual([{ text: 'One' }, { text: 'Two' }, { text: 'Three' }])
    expect(el.diagram!.ids).toHaveLength(3)
    expect(el.diagram!.nodes!.map((n) => n.path)).toEqual([[0], [1], [2]])
    // the shapes are the file's: the first stands where the file put it, a unit off this app's place
    expect(el.diagram!.drawn).toBe(before[DRAWING])
    expect(shown(el)).toEqual(['One', 'Two', 'Three'])
    syncDiagramFrames(opened)
    const reopened = await openPptx(Buffer.from(await savePptx(opened)))
    expect(parts(reopened)).toEqual(before)
  })

  it('takes every edit, keeps its layout part and is laid out by this app from then on', async () => {
    const opened = await openPptx(await known())
    const layoutPart = opened.archive.readText(LAYOUT)
    const id = frame(opened).id
    expect(editDiagramNode(opened, 0, id, 'addAfter', [0], { text: 'New' })?.path).toEqual([1])
    expect(editDiagramNode(opened, 0, id, 'demote', [1])?.path).toEqual([0, 0])
    expect(editDiagramNode(opened, 0, id, 'moveAfter', [0])?.path).toEqual([1])
    expect(editDiagramNode(opened, 0, id, 'setText', [0], { text: 'Second' })).not.toBeNull()
    expect(editDiagramNode(opened, 0, id, 'delete', [2])).not.toBeNull()
    const el = frame(opened)
    expect(el.diagram).toMatchObject({ layout: 'basicProcess', foreign: true })
    expect(el.diagram!.cached).toBeUndefined()
    expect(el.diagram!.items).toEqual([
      { text: 'Second' },
      { text: 'One', children: [{ text: 'New' }] },
    ])
    expect(shown(el)).toEqual(['Second', 'One', 'New'])
    expect(opened.archive.readText(LAYOUT)).toBe(layoutPart)
    const data = opened.archive.readText(DATA)!
    expect(data).toContain(`loTypeId="${OFFICE_LAYOUT}process1"`)
    // the points that present a node that stays are kept; the removed node's went with it
    expect(data.match(/type="pres"/g)).toHaveLength(2)
    // the drawing names its shapes after the nodes, as this app's do
    const drawing = opened.archive.readText(DRAWING)!
    expect(drawing).toBe(el.diagram!.drawn)
    for (const nodeId of el.diagram!.ids!.slice(0, 2)) expect(drawing).toContain(nodeId)
    const saved = Buffer.from(await savePptx(opened))
    expect(await validatePptxParts(saved)).toEqual([])
    // opened again it is this app's drawing for these parts: live, and saved as it is
    const again = await openPptx(saved)
    expect(frame(again).diagram).toMatchObject({ layout: 'basicProcess', foreign: true })
    expect(frame(again).diagram!.cached).toBeUndefined()
    expect(shown(frame(again))).toEqual(['Second', 'One', 'New'])
    const before = parts(again)
    syncDiagramFrames(again)
    expect(parts(await openPptx(Buffer.from(await savePptx(again))))).toEqual(before)
  })

  it('takes a fill for one node, colours, a reset and another layout', async () => {
    const opened = await openPptx(await known())
    const id = frame(opened).id
    expect(setDiagramNodeFormat(opened, 0, id, [1], { fill: '#C00000' })).toBe(true)
    expect(opened.archive.readText(DRAWING)).toContain('<a:srgbClr val="C00000"/>')
    expect(setDiagramAccent(opened, 0, id, 3)).not.toBeNull()
    expect(opened.archive.readText(COLORS)).toContain('"accent3"')
    expect(resetDiagram(opened, 0, id)).not.toBeNull()
    expect(opened.archive.readText(DATA)).not.toContain('C00000')
    // the points that present the nodes stay, for what animates the diagram by them
    expect(opened.archive.readText(DATA)!.match(/type="pres"/g)).toHaveLength(3)
    expect(ownDgmLayout(opened.archive.readText(LAYOUT)!)).toBeNull()
    // another layout is this app's definition under this app's id
    expect(setDiagramLayout(opened, 0, id, 'basicCycle')).not.toBeNull()
    expect(ownDgmLayout(opened.archive.readText(LAYOUT)!)).toBe('basicCycle')
    expect(frame(opened).diagram!.foreign).toBeUndefined()
    expect(readDgmItems(opened.archive.readText(DATA)!)).toEqual([
      { text: 'One' },
      { text: 'Two' },
      { text: 'Three' },
    ])
    expect(await validatePptxParts(Buffer.from(await savePptx(opened)))).toEqual([])
  })

  it('text typed into a placeholder item is no placeholder', async () => {
    const opened = await openPptx(
      await foreignDiagramDeck('basicProcess', ['One', 'Two', 'Three'], {
        officeName: 'process1',
        placeholders: ['Two'],
      }),
    )
    expect(opened.archive.readText(DATA)).toContain('phldr="1"')
    expect(
      editDiagramNode(opened, 0, frame(opened).id, 'setText', [1], { text: 'Typed' }),
    ).not.toBeNull()
    const data = opened.archive.readText(DATA)!
    expect(data).not.toContain('phldr="1"')
    expect(data).toContain('phldrT="[Text]"')
  })

  it('wears the colours of a part that names several, one for each node', async () => {
    const colorful = buildDgmColorsXml()
      .replace(/uniqueId="[^"]*"/, 'uniqueId="urn:other/colors/colorful1"')
      .replace(
        /(<dgm:styleLbl name="node1"><dgm:fillClrLst meth="repeat">)[\s\S]*?(<\/dgm:fillClrLst>)/,
        '$1<a:schemeClr val="accent2"/><a:schemeClr val="accent3"/>$2',
      )
    const opened = await openPptx(
      await foreignDiagramDeck('basicProcess', ['One', 'Two', 'Three'], {
        officeName: 'process1',
        colorsXml: colorful,
      }),
    )
    expect(
      editDiagramNode(opened, 0, frame(opened).id, 'setText', [0], { text: 'First' }),
    ).not.toBeNull()
    const fills = [
      ...opened.archive
        .readText(DRAWING)!
        .matchAll(/prst="roundRect">[\s\S]*?<a:solidFill><a:schemeClr val="(accent\d)"\/>/g),
    ].map((m) => m[1])
    expect(fills).toEqual(['accent2', 'accent3', 'accent2'])
  })
})

describe('a look this app does not draw, on a diagram in a layout it has', () => {
  const withNodeLook = async (spPr: string) => {
    const opened = await openPptx(await known())
    const { archive } = opened
    archive.entries.set(
      DATA,
      Buffer.from(
        archive
          .readText(DATA)!
          .replace(/(<dgm:pt modelId="[^"]+"><dgm:prSet\/>)<dgm:spPr\/>/, `$1${spPr}`),
      ),
    )
    return openPptx(Buffer.from(await savePptx(opened)))
  }

  it("other text goes into the file's own drawing, which keeps the gradient; a new item lays it out", async () => {
    const gradient =
      '<dgm:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst></a:gradFill></dgm:spPr>'
    const again = await withNodeLook(gradient)
    const id = frame(again).id
    const drawing = again.archive.readText(DRAWING)!
    expect(hasUndrawnLook(again.archive.readText(DATA)!)).toBe(true)
    expect(editDiagramNode(again, 0, id, 'setText', [2], { text: 'Third' })).not.toBeNull()
    expect(again.archive.readText(DRAWING)).toBe(
      drawing.replace('<a:t>Three</a:t>', '<a:t>Third</a:t>'),
    )
    expect(frame(again).diagram!.cached).toBe(true)
    // what changes the items is laid out by this app; the gradient stays in the data
    expect(editDiagramNode(again, 0, id, 'addAfter', [2])).not.toBeNull()
    expect(frame(again).diagram!.cached).toBeUndefined()
    expect(again.archive.readText(DATA)).toContain(gradient)
  })

  it('a picture in a node keeps the diagram to its text', async () => {
    const picture =
      '<dgm:spPr><a:blipFill><a:blip/><a:stretch><a:fillRect/></a:stretch></a:blipFill></dgm:spPr>'
    const again = await withNodeLook(picture)
    const id = frame(again).id
    expect(frame(again).diagram).toMatchObject({ layout: null, textOnly: true, cached: true })
    expect(editDiagramNode(again, 0, id, 'addAfter', [2])).toBeNull()
    expect(editDiagramNode(again, 0, id, 'setText', [2], { text: 'Third' })).not.toBeNull()
    expect(again.archive.readText(DATA)).toContain(picture)
    expect(again.archive.readText(DRAWING)).toContain('<a:t>Third</a:t>')
  })

  it('a plain fill or outline of a node is drawn, so it is no such look', async () => {
    const opened = await openPptx(await known())
    expect(hasUndrawnLook(opened.archive.readText(DATA)!)).toBe(false)
    expect(setDiagramNodeFormat(opened, 0, frame(opened).id, [0], { fill: '#C00000' })).toBe(true)
    expect(hasUndrawnLook(opened.archive.readText(DATA)!)).toBe(false)
    // a quick style with effects is one
    const styled = opened.archive
      .readText(DATA)!
      .replace(/qsTypeId="[^"]*"/, 'qsTypeId="urn:other/quickstyle/3d1"')
    expect(hasUndrawnLook(styled)).toBe(true)
    expect(hasUndrawnLook(styled.replace('quickstyle/3d1', 'quickstyle/simple1#2'))).toBe(false)
  })
})

describe('a diagram in a layout this app has no geometry for', () => {
  it('takes other text for an item, shown in the shape the file drew for it', async () => {
    const opened = await openPptx(await other())
    const el = frame(opened)
    expect(el.diagram).toMatchObject({ layout: null, foreign: true, cached: true, textOnly: true })
    const before = opened.archive.readText(DRAWING)!
    const layoutPart = opened.archive.readText(LAYOUT)
    expect(editDiagramNode(opened, 0, el.id, 'setText', [1], { text: 'T<&' })).toEqual({
      slide: opened.deck.slides[0],
      elementId: el.id,
      path: [1],
    })
    const after = opened.archive.readText(DRAWING)!
    expect(after).toBe(before.replace('<a:t>Two</a:t>', '<a:t>T&lt;&amp;</a:t>'))
    expect(shown(frame(opened))).toEqual(['One', 'T<&', 'Three'])
    expect(frame(opened).diagram!.items[1]).toEqual({ text: 'T<&' })
    expect(frame(opened).diagram!.cached).toBe(true)
    expect(opened.archive.readText(LAYOUT)).toBe(layoutPart)
    // the points that present the nodes are untouched
    expect(opened.archive.readText(DATA)!.match(/type="pres"/g)).toHaveLength(3)
    const saved = Buffer.from(await savePptx(opened))
    expect(await validatePptxParts(saved)).toEqual([])
    expect(shown(frame(await openPptx(saved)))).toEqual(['One', 'T<&', 'Three'])
  })

  it('refuses what would change its items, and changes nothing', async () => {
    const opened = await openPptx(await other())
    const id = frame(opened).id
    const before = parts(opened)
    for (const action of [
      'addAfter',
      'addBefore',
      'promote',
      'demote',
      'moveAfter',
      'delete',
    ] as const)
      expect(editDiagramNode(opened, 0, id, action, [1]), action).toBeNull()
    expect(editDiagramNode(opened, 0, id, 'setText', [1], { text: 'Two' })).toBeNull()
    expect(setDiagramLayout(opened, 0, id, 'basicCycle')).toBeNull()
    expect(setDiagramAccent(opened, 0, id, 2)).toBeNull()
    expect(resetDiagram(opened, 0, id)).toBeNull()
    expect(setDiagramNodeFormat(opened, 0, id, [0], { fill: '#C00000' })).toBe(false)
    expect(setDiagramItems(opened, 0, id, ['One', 'Two'])).toBeNull()
    expect(parts(opened)).toEqual(before)
  })

  it('takes the same items with other text all at once', async () => {
    const opened = await openPptx(await other())
    const id = frame(opened).id
    expect(setDiagramItems(opened, 0, id, ['Uno', 'Two', 'Tres'])).not.toBeNull()
    expect(shown(frame(opened))).toEqual(['Uno', 'Two', 'Tres'])
    expect(readDgmItems(opened.archive.readText(DATA)!).map((i) => i.text)).toEqual([
      'Uno',
      'Two',
      'Tres',
    ])
  })

  it('converts to shapes and to text from its drawing and its items', async () => {
    const a = await openPptx(await other(NESTED))
    const shapes = convertDiagramToShapes(a, 0, frame(a).id)
    const group = a.deck.slides[0]!.elements.find((e) => e.id === shapes?.elementId) as GroupElement
    expect(group.type).toBe('group')
    expect(group.children.length).toBeGreaterThanOrEqual(3)
    expect([...a.archive.entries.keys()].some((k) => k.startsWith('ppt/diagrams/'))).toBe(false)
    expect(await validatePptxParts(Buffer.from(await savePptx(a)))).toEqual([])

    const b = await openPptx(await other(NESTED))
    const text = convertDiagramToText(b, 0, frame(b).id)
    const box = b.deck.slides[0]!.elements.find((e) => e.id === text?.elementId) as TextElement
    expect(box.text!.paragraphs.map((p) => p.runs.map((r) => r.text).join(''))).toEqual([
      'One',
      'A',
      'B',
      'Two',
      'Three',
    ])
  })

  it('a picture its drawing is filled with goes to the slide with the shapes', async () => {
    const opened = await openPptx(await other())
    const { archive } = opened
    archive.entries.set('ppt/media/image9.png', Buffer.from([0x89, 0x50, 0x4e, 0x47]))
    archive.entries.set(
      'ppt/diagrams/_rels/drawing1.xml.rels',
      Buffer.from(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image9.png"/></Relationships>',
      ),
    )
    const drawing = archive
      .readText(DRAWING)!
      .replace(
        'xmlns:a=',
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a=',
      )
      .replace(
        /<a:solidFill>[\s\S]*?<\/a:solidFill>/,
        '<a:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>',
      )
    archive.entries.set(DRAWING, Buffer.from(drawing, 'utf8'))
    const reopened = await openPptx(Buffer.from(await savePptx(opened)))
    const r = convertDiagramToShapes(reopened, 0, frame(reopened).id)
    expect(r).not.toBeNull()
    const slide = reopened.deck.slides[0]!
    const rels = reopened.archive.readRels(slide.path)
    const image = [...rels.values()].find((rel) => rel.type.endsWith('/image'))
    expect(image?.target).toBe('../media/image9.png')
    const group = slide.elements.find((e) => e.id === r!.elementId) as GroupElement
    expect(JSON.stringify(group.children)).toContain('image9.png')
  })
})

describe('the text of a cached drawing after an edit of the data', () => {
  const pt = (id: string, text: string, extra = '') =>
    `<dgm:pt modelId="${id}"><dgm:prSet${extra}/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p>` +
    `${text ? `<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r>` : '<a:endParaRPr lang="en-US"/>'}</a:p></dgm:t></dgm:pt>`
  const data = (texts: string[]) =>
    '<dgm:dataModel><dgm:ptLst><dgm:pt modelId="D" type="doc"><dgm:prSet/></dgm:pt>' +
    texts.map((t, i) => pt(`N${i}`, t)).join('') +
    '<dgm:pt modelId="P" type="pres"><dgm:prSet presAssocID="N0"/></dgm:pt></dgm:ptLst><dgm:cxnLst>' +
    texts
      .map(
        (_t, i) =>
          `<dgm:cxn modelId="C${i}" srcId="D" destId="N${i}" srcOrd="${i}" destOrd="0"/>` +
          `<dgm:cxn modelId="O${i}" type="presOf" srcId="N${i}" destId="P" srcOrd="0" destOrd="${i}"/>`,
      )
      .join('') +
    '</dgm:cxnLst></dgm:dataModel>'
  const para = (text: string, lvl: number) =>
    `<a:p><a:pPr lvl="${lvl}"/><a:r><a:rPr lang="en-US" sz="1400"/><a:t>${text}</a:t></a:r></a:p>`
  const drawing = (texts: string[]) =>
    '<dsp:drawing><dsp:spTree><dsp:sp modelId="P"><dsp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9" cy="9"/></a:xfrm></dsp:spPr>' +
    `<dsp:txBody><a:bodyPr/><a:lstStyle/>${texts.map((t, i) => para(t, i ? 1 : 0)).join('')}</dsp:txBody></dsp:sp></dsp:spTree></dsp:drawing>`

  it('lands in the paragraph a shape that shows several nodes has for that node', () => {
    const before = data(['Head', 'First', 'Second'])
    const after = setDgmNodeTexts(before, new Map([['N2', 'Other']]))!
    const r = patchDgmDrawingText(drawing(['Head', 'First', 'Second']), before, after)
    expect(r.stale).toEqual([])
    expect(r.xml).toBe(drawing(['Head', 'First', 'Other']))
  })

  it('a line feed in the text is another paragraph of the item, in the look of its run', () => {
    const before = data(['Head'])
    const after = setDgmNodeTexts(before, new Map([['N0', 'A\nBc']]))!
    const r = patchDgmDrawingText(drawing(['Head']), before, after)
    expect(r.xml).toContain(
      '<a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US" sz="1400"/><a:t>A</a:t></a:r></a:p>' +
        '<a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US" sz="1400"/><a:t>Bc</a:t></a:r></a:p>',
    )
  })

  it('longer text is set smaller, so it fits where the shorter text did; shorter text keeps the size', () => {
    const before = data(['Head'])
    const longer = setDgmNodeTexts(before, new Map([['N0', 'A much longer heading']]))!
    const r = patchDgmDrawingText(drawing(['Head']), before, longer)
    // four letters to twenty-one: the square root of the ratio, to the whole point
    expect(r.xml).toContain('<a:rPr lang="en-US" sz="600"/><a:t>A much longer heading</a:t>')
    const shorter = setDgmNodeTexts(before, new Map([['N0', 'Hi']]))!
    expect(patchDgmDrawingText(drawing(['Head']), before, shorter).xml).toContain(
      '<a:rPr lang="en-US" sz="1400"/><a:t>Hi</a:t>',
    )
  })

  it('names the node it found no paragraph for, and leaves the drawing', () => {
    const before = data(['Head', 'First', 'Second'])
    const after = setDgmNodeTexts(before, new Map([['N1', 'Other']]))!
    // the shape has fewer paragraphs than the nodes it shows
    const r = patchDgmDrawingText(drawing(['Head', 'Second']), before, after)
    expect(r.stale).toEqual(['N1'])
    expect(r.xml).toBe(drawing(['Head', 'Second']))
  })

  it('only a point with text stops being a placeholder', () => {
    const xml = `<x>${pt('A', 'Typed', ' phldrT="[Text]" phldr="1"')}${pt('B', '', ' phldrT="[Text]" phldr="1"')}</x>`
    const out = clearFilledPlaceholders(xml)
    expect(out).toContain('<dgm:pt modelId="A"><dgm:prSet phldrT="[Text]"/>')
    expect(out).toContain('<dgm:pt modelId="B"><dgm:prSet phldrT="[Text]" phldr="1"/>')
  })

  it("a colours part of this app's own leaves the drawing as the layout made it", () => {
    const xml =
      '<dsp:sp modelId="a"><dsp:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></dsp:spPr></dsp:sp>'
    expect(paletteDrawing(xml, buildDgmColorsXml(), 'node1')).toBe(xml)
    expect(paletteDrawing(xml, undefined, 'node1')).toBe(xml)
  })
})

describe("a fill picked for every node of another application's diagram", () => {
  it("goes to the nodes' own points, and Reset Graphic brings the part's colours back", async () => {
    const colorsXml = buildDgmColorsXml().replace(
      /uniqueId="[^"]*"/,
      'uniqueId="urn:other/colors/accent1_2"',
    )
    const opened = await openPptx(
      await foreignDiagramDeck('basicProcess', ['One', 'Two', 'Three'], {
        officeName: 'process1',
        colorsXml,
      }),
    )
    const id = frame(opened).id
    expect(setDiagramFormat(opened, 0, id, { fill: '#C00000', text: { bold: true } })).toBe(true)
    expect(opened.archive.readText(COLORS)).toBe(colorsXml)
    const data = opened.archive.readText(DATA)!
    expect(data.match(/<dgm:spPr><a:solidFill><a:srgbClr val="C00000"\/>/g)).toHaveLength(3)
    expect(data.match(/<a:rPr b="1"\/>/g)).toHaveLength(3)
    expect(opened.archive.readText(DRAWING)!.match(/<a:srgbClr val="C00000"\/>/g)).toHaveLength(3)
    expect(resetDiagram(opened, 0, id)).not.toBeNull()
    expect(opened.archive.readText(DRAWING)).not.toContain('C00000')
    expect(opened.archive.readText(COLORS)).toBe(colorsXml)
  })
})

describe('a shape PowerPoint drew for an item and the items under it', () => {
  // the text body of a Basic Process step with one bullet, as PowerPoint 16 wrote it
  const P = '{3461A4D3-4E11-D546-B8B0-938DCB1F8C28}'
  const ONE = '{B95A7A01-BBAD-664F-9296-94BFFBD93D66}'
  const KID = '{052F476E-97ED-4263-8EFB-CC0189C7A295}'
  const LAST = '{11111111-2222-4333-8444-555555555555}'
  const head =
    '<a:p><a:pPr marL="0" lvl="0" indent="0" algn="l" defTabSz="222250"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:spcAft><a:spcPct val="35000"/></a:spcAft><a:buNone/></a:pPr>'
  const bullet =
    '<a:p><a:pPr marL="57150" lvl="1" indent="-57150" algn="l" defTabSz="177800"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:spcAft><a:spcPct val="15000"/></a:spcAft><a:buChar char="•"/></a:pPr>'
  const drawn = (one: string, kid: string) =>
    `<dsp:drawing><dsp:spTree><dsp:sp modelId="${P}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="673" y="268593"/><a:ext cx="139485" cy="386142"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 10000"/></a:avLst></a:prstGeom></dsp:spPr>` +
    '<dsp:txBody><a:bodyPr spcFirstLastPara="0" vert="horz" wrap="square" lIns="19050" tIns="19050" rIns="19050" bIns="19050" numCol="1" spcCol="1270" anchor="t" anchorCtr="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>' +
    `${head}<a:r><a:rPr lang="en-US" sz="500" kern="1200"/><a:t>${one}</a:t></a:r><a:endParaRPr lang="en-US" sz="500" kern="1200"/></a:p>` +
    `${kid}</dsp:txBody><dsp:txXfrm><a:off x="4758" y="272678"/><a:ext cx="131315" cy="377972"/></dsp:txXfrm></dsp:sp></dsp:spTree></dsp:drawing>`
  const kidRun = (text: string) =>
    `${bullet}<a:r><a:rPr lang="en-US" sz="400" kern="1200"/><a:t>${text}</a:t></a:r></a:p>`
  const node = (id: string, text: string) =>
    `<dgm:pt modelId="${id}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p>${text ? `<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r>` : '<a:endParaRPr lang="en-US"/>'}</a:p></dgm:t></dgm:pt>`
  const model = (kids: Array<[string, string]>) =>
    '<dgm:dataModel><dgm:ptLst><dgm:pt modelId="D" type="doc"><dgm:prSet/></dgm:pt>' +
    node(ONE, 'One') +
    kids.map(([id, text]) => node(id, text)).join('') +
    `<dgm:pt modelId="${P}" type="pres"><dgm:prSet presAssocID="${ONE}" presName="node"/><dgm:spPr/></dgm:pt></dgm:ptLst><dgm:cxnLst>` +
    `<dgm:cxn modelId="c0" srcId="D" destId="${ONE}" srcOrd="0" destOrd="0"/>` +
    `<dgm:cxn modelId="p0" type="presOf" srcId="${ONE}" destId="${P}" srcOrd="0" destOrd="0"/>` +
    kids
      .map(
        ([id], i) =>
          `<dgm:cxn modelId="c${i + 1}" srcId="${ONE}" destId="${id}" srcOrd="${i}" destOrd="0"/>` +
          `<dgm:cxn modelId="p${i + 1}" type="presOf" srcId="${id}" destId="${P}" srcOrd="0" destOrd="${i + 1}"/>`,
      )
      .join('') +
    '</dgm:cxnLst></dgm:dataModel>'

  it('other text for the bullet is in the bullet paragraph, which keeps its level, mark and size', () => {
    const before = model([[KID, 'Kid']])
    const r = patchDgmDrawingText(
      drawn('One', kidRun('Kid')),
      before,
      setDgmNodeTexts(before, new Map([[KID, 'Son']]))!,
    )
    expect(r.stale).toEqual([])
    expect(r.xml).toBe(drawn('One', kidRun('Son')))
  })

  it('other text for the item above is in its own paragraph, and the bullet is untouched', () => {
    const before = model([[KID, 'Kid']])
    const r = patchDgmDrawingText(
      drawn('One', kidRun('Kid')),
      before,
      setDgmNodeTexts(before, new Map([[ONE, 'Uno']]))!,
    )
    expect(r.stale).toEqual([])
    // the paragraph is written again from its own properties: the end mark keeps its place
    expect(r.xml).toBe(drawn('Uno', kidRun('Kid')))
  })

  it('an empty bullet the shape has no paragraph for does not hide the others, and takes the look beside it when text is typed', () => {
    const before = model([
      [KID, 'Kid'],
      [LAST, ''],
    ])
    const one = patchDgmDrawingText(
      drawn('One', kidRun('Kid')),
      before,
      setDgmNodeTexts(before, new Map([[KID, 'Son']]))!,
    )
    expect(one.stale).toEqual([])
    expect(one.xml).toBe(drawn('One', kidRun('Son')))
    const typed = patchDgmDrawingText(
      drawn('One', kidRun('Kid')),
      before,
      setDgmNodeTexts(before, new Map([[LAST, 'New']]))!,
    )
    expect(typed.stale).toEqual([])
    expect(typed.xml).toBe(drawn('One', kidRun('Kid') + kidRun('New')))
  })
})

describe('patch the drawing or lay the diagram out again', () => {
  const gradient =
    '<dgm:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst></a:gradFill></dgm:spPr>'
  // the fixture's drawing has no shape named for the items under another: they cannot be patched
  const nested = async (officeName: string, look: string) => {
    const opened = await openPptx(await foreignDiagramDeck('basicProcess', NESTED, { officeName }))
    const { archive } = opened
    archive.entries.set(
      DATA,
      Buffer.from(
        archive
          .readText(DATA)!
          .replace(/(<dgm:pt modelId="[^"]+"><dgm:prSet\/>)<dgm:spPr\/>/, `$1${look}`),
      ),
    )
    return openPptx(Buffer.from(await savePptx(opened)))
  }
  const mode = (opened: OpenedPptx, path: number[]) => {
    const parts = diagramParts(opened, 0, frame(opened).id)!
    const id = frame(opened).diagram!.ids![path.length === 1 ? (path[0] ? 3 + path[0] - 1 : 0) : 1]!
    return diagramTextEditMode(opened, parts, new Map([[id, 'Other']]))
  }

  it('a plain diagram in a layout this app has is laid out again', async () => {
    const opened = await nested('process1', '<dgm:spPr/>')
    expect(mode(opened, [0])).toBe('relay')
  })

  it('a look this app does not draw: the text goes into the drawing where the drawing shows the item', async () => {
    const opened = await nested('process1', gradient)
    expect(mode(opened, [0])).toBe('patch')
  })

  it('and where it does not, the diagram is laid out again all the same: the text shows, and the data keeps the look', async () => {
    const opened = await nested('process1', gradient)
    expect(mode(opened, [0, 0])).toBe('relay')
    const id = frame(opened).id
    expect(editDiagramNode(opened, 0, id, 'setText', [0, 0], { text: 'Other' })).not.toBeNull()
    expect(frame(opened).diagram!.cached).toBeUndefined()
    expect(shown(frame(opened))).toContain('Other')
    expect(opened.archive.readText(DATA)).toContain(gradient)
  })

  it('a diagram kept to its text takes no text its drawing cannot show', async () => {
    const opened = await nested('radial9', '<dgm:spPr/>')
    expect(mode(opened, [0])).toBe('patch')
    expect(mode(opened, [0, 0])).toBe('none')
    const before = parts(opened)
    expect(
      editDiagramNode(opened, 0, frame(opened).id, 'setText', [0, 0], { text: 'Other' }),
    ).toBeNull()
    expect(parts(opened)).toEqual(before)
  })
})
