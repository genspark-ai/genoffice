/**
 * Dragging in a paragraph that holds several drawings: Word refuses a file with
 * a wp:anchor that has no wrap element, so every one of them must keep its own.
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
