import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  applyPictureFormat,
  resetSelectedPicture,
  selectedPicture,
} from '../src/renderer/editor/picture-format'

const A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main'
const NS =
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

const BLIP_EXT =
  `<a:blip r:embed="rId10"><a:grayscl/><a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}">` +
  `<a14:imgProps xmlns:a14="${A14_NS}"><a14:imgLayer r:embed="rIdL">` +
  '<a14:imgEffect><a14:brightnessContrast bright="20000"/></a14:imgEffect>' +
  '</a14:imgLayer></a14:imgProps></a:ext></a:extLst></a:blip>'

const PICTURE =
  '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
  `<pic:blipFill>${BLIP_EXT}<a:srcRect l="10000"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  '<pic:spPr><a:xfrm rot="5400000"><a:off x="0" y="0"/><a:ext cx="914400" cy="685800"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  '<a:ln w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></pic:spPr></pic:pic>'

const DRAWING =
  `<w:drawing><wp:inline ${NS}><wp:extent cx="914400" cy="685800"/>` +
  '<wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData ' +
  'uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  PICTURE +
  '</a:graphicData></a:graphic></wp:inline></w:drawing>'

async function correctedDoc(bodyXml: string) {
  return buildDocx({
    bodyXml,
    withImage: true,
    extraRels:
      '<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/orig.png"/>',
    binaryParts: [
      {
        path: 'word/media/orig.png',
        base64:
          'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
        extension: 'png',
        contentType: 'image/png',
      },
    ],
  })
}

function makeEditor(parsed: Awaited<ReturnType<typeof parseDocx>>) {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
}

function selectNode(editor: Editor, name: string) {
  let at = -1
  editor.state.doc.descendants((node, pos) => {
    if (at < 0 && node.type.name === name) at = pos
    return at < 0
  })
  expect(at).toBeGreaterThanOrEqual(0)
  editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, at)))
  return at
}

async function savedXml(editor: Editor, parsed: Awaited<ReturnType<typeof parseDocx>>) {
  const plan = pmDocToSavePlan(editor.getJSON() as never, parsed.blocks)
  const out = await saveDocx(parsed, plan.saveBlocks, {
    ...(plan.newPictures ? { newPictures: plan.newPictures } : {}),
  })
  const zip = await JSZip.loadAsync(out)
  return {
    out,
    docXml: await zip.file('word/document.xml')!.async('string'),
  }
}

describe('Reset Picture', () => {
  it('restores an in-line picture whose colour and corrections were saved', async () => {
    const parsed = await parseDocx(
      await correctedDoc(`<w:p><w:r><w:t>hello </w:t></w:r><w:r>${DRAWING}</w:r></w:p>`),
    )
    const editor = makeEditor(parsed)
    selectNode(editor, 'docInlineImage')
    const pic = selectedPicture(editor)!
    // the original picture behind the corrections is read for the browser
    expect(pic.node.attrs.layerDataUrl).toBeTruthy()
    expect(pic.node.attrs.effects).toMatchObject({ grayscale: true })
    expect(applyPictureFormat(editor, [{ op: 'reset' }])).toBe(true)
    const after = selectedPicture(editor)!
    expect(after.format.imgEffects).toEqual([])
    expect(after.format.blipFx).toEqual([])
    expect(after.node.attrs.effects).toBeNull()
    expect(after.node.attrs.border).toBeNull()
    expect(String(after.node.attrs.xml)).not.toContain('imgProps')
    const { out, docXml } = await savedXml(editor, parsed)
    expect(docXml).not.toContain('grayscl')
    expect(docXml).not.toContain('brightnessContrast')
    expect(docXml).not.toContain('imgLayer')
    const reread = await parseDocx(out)
    const run = reread.blocks.flatMap((b) => b.runs ?? []).find((r) => r.image)
    expect(run?.image?.effects).toBeUndefined()
  })

  it('clears the formatting, outline, rotation and colour CSS attributes of a picture block', async () => {
    const parsed = await parseDocx(await correctedDoc(`<w:p><w:r>${DRAWING}</w:r></w:p>`))
    const editor = makeEditor(parsed)
    selectNode(editor, 'docProtected')
    const pic = selectedPicture(editor)!
    expect(pic.node.attrs.imageEffects).toMatchObject({ grayscale: true })
    expect(pic.node.attrs.imageBorder).toBeTruthy()
    expect(applyPictureFormat(editor, [{ op: 'reset' }])).toBe(true)
    const after = selectedPicture(editor)!
    expect(after.node.attrs.pictureFormat).toBeNull()
    expect(after.node.attrs.imageEffects).toBeNull()
    expect(after.node.attrs.imageBorder).toBeNull()
    expect(after.node.attrs.imageRotDeg).toBeNull()
    // Reset Picture keeps the crop
    expect(after.node.attrs.imageCrop).toMatchObject({ l: 0.1 })
    const { docXml } = await savedXml(editor, parsed)
    expect(docXml).not.toContain('grayscl')
    expect(docXml).not.toContain('FF0000')
    expect(docXml).not.toContain('rot="5400000"')
    expect(docXml).toContain('srcRect')
  })

  it('Reset Picture & Size removes the crop and sets the original size in one step', async () => {
    const parsed = await parseDocx(await correctedDoc(`<w:p><w:r>${DRAWING}</w:r></w:p>`))
    const editor = makeEditor(parsed)
    selectNode(editor, 'docProtected')
    expect(resetSelectedPicture(editor, { crop: true, size: { w: 12, h: 9 } })).toBe(true)
    const after = selectedPicture(editor)!
    expect(after.node.attrs.imageCrop).toBeNull()
    expect(after.node.attrs.imageWidthPx).toBe(12)
    expect(after.node.attrs.imageHeightPx).toBe(9)
    expect(after.node.attrs.pictureFormat).toBeNull()
    const { docXml } = await savedXml(editor, parsed)
    expect(docXml).not.toContain('srcRect')
  })

  it('keeps the CSS attributes in step when a colour is applied and then reset', async () => {
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: '<w:p><w:r><w:t>x</w:t></w:r></w:p>' }),
    )
    const editor = makeEditor(parsed)
    const node = editor.state.schema.nodes.docProtected.create({
      docxIndex: null,
      blockType: 'image',
      label: 'Image',
      imageDataUrl:
        'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
      imageWidthPx: 10,
      imageHeightPx: 10,
      genImage: {
        base64:
          'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
        mime: 'image/png',
        widthPx: 10,
        heightPx: 10,
      },
    })
    editor.view.dispatch(editor.state.tr.insert(editor.state.doc.content.size - 1, node))
    selectNode(editor, 'docProtected')
    expect(applyPictureFormat(editor, [{ op: 'recolor', kind: 'grayscale' }])).toBe(true)
    expect(selectedPicture(editor)!.node.attrs.imageEffects).toMatchObject({ grayscale: true })
    expect(applyPictureFormat(editor, [{ op: 'reset' }])).toBe(true)
    expect(selectedPicture(editor)!.node.attrs.imageEffects).toBeNull()
    expect(selectedPicture(editor)!.node.attrs.pictureFormat).toBeNull()
  })
})
