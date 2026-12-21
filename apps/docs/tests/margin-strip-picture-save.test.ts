import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

const picture = (positionH: string) =>
  '<w:p><w:r><w:drawing>' +
  '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  positionH +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="457200" cy="457200"/>' +
  '<wp:wrapSquare wrapText="bothSides"/>' +
  '<wp:docPr id="1" name="Picture 1"/>' +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill></pic:pic>' +
  '</a:graphicData></a:graphic>' +
  '</wp:anchor>' +
  '</w:drawing></w:r></w:p>'

describe('a moved side-margin strip picture', () => {
  it.each([
    ['leftMargin', '<wp:posOffset>182880</wp:posOffset>'],
    ['rightMargin', '<wp:posOffset>182880</wp:posOffset>'],
    ['leftMargin', '<wp:align>center</wp:align>'],
  ])('anchored to %s by %s reopens where it was dropped', async (strip, pos) => {
    const positionH = `<wp:positionH relativeFrom="${strip}">${pos}</wp:positionH>`
    const source = await buildDocx({ bodyXml: picture(positionH), withImage: true })
    const parsed = await parseDocx(source)
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    expect(pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).changedCount).toBe(0)

    const was = Number(editor.state.doc.nodeAt(0)!.attrs.imageOffsetXEmu)
    const dropped = was + 95250
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 0)))
    editor.commands.updateAttributes('docProtected', { imageOffsetXEmu: dropped })
    const saved = await saveDocx(
      parsed,
      pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks,
    )
    const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
    expect(xml).toContain(
      `<wp:positionH relativeFrom="margin"><wp:posOffset>${dropped}</wp:posOffset></wp:positionH>`,
    )
    expect((await parseDocx(saved)).blocks[0].imageOffsetXEmu).toBe(dropped)
    editor.destroy()
  })
})
