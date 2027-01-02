/**
 * Dragging drawings: a paragraph holding several of them keeps a wrap on
 * each, and a single drawing whose explicit target cannot be resolved still
 * moves through save and reopen when it is the only drawing there.
 */
import { Editor } from '@tiptap/core'
import { afterEach, describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { buildShapeParagraphXml, parseDocx, saveDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

const PX = 9525
const place = (x: number) =>
  `<wp:positionH relativeFrom="column"><wp:posOffset>${x * PX}</wp:posOffset></wp:positionH>` +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
const size = `<wp:extent cx="${120 * PX}" cy="${60 * PX}"/>`
const graphic = (id: number) =>
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>' +
  `<pic:nvPicPr><pic:cNvPr id="${id}" name="p"/><pic:cNvPicPr/></pic:nvPicPr>` +
  '<pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill>' +
  `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${120 * PX}" cy="${60 * PX}"/></a:xfrm></pic:spPr>` +
  '</pic:pic></a:graphicData></a:graphic>'

const box = (id: number, x: number) =>
  buildShapeParagraphXml({
    prst: 'rect',
    withTextbox: true,
    id,
    widthEmu: 120 * PX,
    heightEmu: 60 * PX,
  })
    .replace(/<wp:positionH[\s\S]*?<\/wp:positionV>/, place(x))
    .replace(/^<w:p>|<\/w:p>$/g, '')
const picture = (id: number, x: number) =>
  '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" ' +
  'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  `<wp:simplePos x="0" y="0"/>${place(x)}${size}<wp:wrapSquare wrapText="bothSides"/>` +
  `<wp:docPr id="${id}" name="p"/>${graphic(id)}</wp:anchor></w:drawing></w:r>`
const inlinePicture = (id: number) =>
  `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">${size}` +
  `<wp:docPr id="${id}" name="p"/>${graphic(id)}</wp:inline></w:drawing></w:r>`

let editor: Editor | null = null
afterEach(() => {
  editor?.destroy()
  editor = null
})

/** the drawings of the saved file after the paragraph was dragged by its handle: kind, place, wraps */
async function dragged(runs: string): Promise<Array<[string, number[], number]>> {
  const bodyXml = `<w:p>${runs}</w:p><w:p><w:r><w:t>Body</w:t></w:r></w:p>`
  const parsed = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
  editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  const handle = editor.view.dom.querySelector('.doc-protected-textboxes .doc-move-handle')!
  const at = (x: number, y: number) => ({ bubbles: true, button: 0, clientX: x, clientY: y })
  handle.dispatchEvent(new MouseEvent('mousedown', at(10, 10)))
  window.dispatchEvent(new MouseEvent('mousemove', at(80, 50)))
  window.dispatchEvent(new MouseEvent('mouseup', at(80, 50)))
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  const bytes = await saveDocx(parsed, plan.saveBlocks)
  const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
  return Array.from(
    xml.matchAll(/<wp:(anchor|inline)[\s>][\s\S]*?<\/wp:\1>/g),
    ([drawing, kind]) => [
      kind,
      Array.from(drawing.matchAll(/<wp:posOffset>(-?\d+)</g), (m) => Number(m[1]) / PX),
      drawing.match(/<wp:wrap(?:None|Square|Tight|Through|TopAndBottom)\b/g)?.length ?? 0,
    ],
  )
}

describe('dragging a paragraph with several drawings', () => {
  it.each([
    ['two text boxes', box(1, 0) + box(2, 300)],
    ['two pictures', picture(1, 0) + picture(2, 300)],
    ['a text box and a picture', box(1, 0) + picture(2, 300)],
    ['a picture and a text box', picture(1, 0) + box(2, 300)],
  ])('keeps one wrap on each of %s', async (_name, runs) => {
    expect(await dragged(runs)).toEqual([
      ['anchor', [70, 40], 1],
      ['anchor', [300, 0], 1],
    ])
  })

  it('gives the wrap to the text box that moved, not to the picture in line before it', async () => {
    expect(await dragged(inlinePicture(1) + box(2, 300))).toEqual([
      ['inline', [], 0],
      ['anchor', [370, 40], 1],
    ])
  })
})

const groupChild = (id: number, x: number, y: number, w: number, h: number, text = '') =>
  `<wps:wsp><wps:cNvPr id="${id}" name="Child ${id}"/><wps:cNvSpPr/><wps:spPr>` +
  `<a:xfrm><a:off x="${x * PX}" y="${y * PX}"/><a:ext cx="${w * PX}" cy="${h * PX}"/></a:xfrm>` +
  `<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></wps:spPr>` +
  (text
    ? `<wps:txbx><w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent></wps:txbx>`
    : '') +
  `<wps:bodyPr/></wps:wsp>`

const fileGroup = (children: string) =>
  `<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" ` +
  `relativeHeight="5" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
  `<wp:simplePos x="0" y="0"/>` +
  `<wp:positionH relativeFrom="column"><wp:posOffset>${60 * PX}</wp:posOffset></wp:positionH>` +
  `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${20 * PX}</wp:posOffset></wp:positionV>` +
  `<wp:extent cx="${320 * PX}" cy="${160 * PX}"/><wp:wrapNone/><wp:docPr id="50" name="Group 50"/>` +
  `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">` +
  `<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>` +
  `<a:off x="0" y="0"/><a:ext cx="${320 * PX}" cy="${160 * PX}"/>` +
  `<a:chOff x="0" y="0"/><a:chExt cx="${320 * PX}" cy="${160 * PX}"/>` +
  `</a:xfrm></wpg:grpSpPr>${children}</wpg:wgp>` +
  `</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`

async function openXml(bodyXml: string) {
  return parseDocx(await buildDocx({ bodyXml }))
}

function objectAt(editor: Editor): number {
  let at = -1
  editor.state.doc.descendants((node, pos) => {
    if (at === -1 && node.type.name === 'docProtected') at = pos
    return at === -1
  })
  return at
}

async function savedDocumentXml(editor: Editor, parsed: Awaited<ReturnType<typeof parseDocx>>) {
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  const bytes = await saveDocx(parsed, plan.saveBlocks)
  const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
  return { bytes, xml }
}

describe('dragging a drawing whose explicit target is missing', () => {
  it('moves a carried drawing without text boxes and keeps its place after reopening', async () => {
    const parsed = await openXml('<w:p><w:r><w:t>Body</w:t></w:r></w:p>')
    editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const carried = editor.schema.nodes.docProtected.create({
      docxIndex: null,
      blockType: 'passthrough',
      label: 'Drawing',
      genXml: buildShapeParagraphXml({ prst: 'rect', withTextbox: false, id: 7 }),
    })
    editor.view.dispatch(editor.state.tr.insert(editor.state.doc.content.size, carried))
    const at = objectAt(editor)
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(at, undefined, {
        ...editor.state.doc.nodeAt(at)!.attrs,
        imageWrap: 'square-left',
        imageOffsetXEmu: 600000,
        imageOffsetYEmu: 700000,
      }),
    )
    const { bytes, xml } = await savedDocumentXml(editor, parsed)
    expect(xml).toContain('<wp:posOffset>600000</wp:posOffset>')
    expect(xml).toContain('<wp:posOffset>700000</wp:posOffset>')
    const reopened = await parseDocx(bytes)
    const block = reopened.blocks.find((b) => b.originalXml?.includes('name="rect 7"'))
    expect(block?.imageOffsetXEmu).toBe(600000)
    expect(block?.imageOffsetYEmu).toBe(700000)
  })

  it('moves a dragged file group whose first XML member is not its first box', async () => {
    const bodyXml = fileGroup(
      groupChild(2, 140, 20, 80, 80) +
        groupChild(1, 0, 0, 100, 60, 'One') +
        groupChild(3, 60, 110, 120, 40, 'Three'),
    )
    const parsed = await openXml(bodyXml)
    const original = parsed.blocks.find((b) => b.textboxes?.length)!
    expect(original.textboxes!.map((b) => b.shapeId)).toEqual(['1', '3'])
    const firstCnvPr = /<(?:wps|pic):cNvPr\b[^>]*\bid="([^"]+)"/.exec(original.originalXml!)
    expect(firstCnvPr?.[1]).toBe('2')
    editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const at = objectAt(editor)
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(at, undefined, {
        ...editor.state.doc.nodeAt(at)!.attrs,
        imageOffsetXEmu: 70 * PX,
        imageOffsetYEmu: 25 * PX,
      }),
    )
    const { bytes, xml } = await savedDocumentXml(editor, parsed)
    expect(xml).toContain(
      `<wp:positionH relativeFrom="column"><wp:posOffset>${70 * PX}</wp:posOffset></wp:positionH>`,
    )
    expect(xml).toContain(
      `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${25 * PX}</wp:posOffset></wp:positionV>`,
    )
    const reopened = await parseDocx(bytes)
    const block = reopened.blocks.find((b) => b.textboxes?.length)!
    expect(block.imageOffsetXEmu).toBe(70 * PX)
    expect(block.imageOffsetYEmu).toBe(25 * PX)
    expect(block.textboxes!.map((b) => b.shapeId)).toEqual(['1', '3'])
  })
})
