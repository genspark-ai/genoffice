import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import type { Node as PmNode } from '@tiptap/pm/model'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { pictureFormatOf, toXml } from '@genoffice/docx-engine/picture-fx'
import { buildDocx, TINY_PNG_BASE64 } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan } from '../src/renderer/editor/convert'
import { editorExtensions, pictureIntoLine } from '../src/renderer/editor/extensions'
import { applyPictureFormat, selectedPicture } from '../src/renderer/editor/picture-format'

const A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main'
const NS =
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

/** a picture paragraph whose blip is already brightened in Word, original kept as .wdp */
const BRIGHTENED_PICTURE =
  `<w:p><w:r><w:drawing><wp:inline ${NS}>` +
  '<wp:extent cx="914400" cy="685800"/><wp:docPr id="1" name="Picture 1"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
  `<pic:blipFill><a:blip r:embed="rId10"><a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}">` +
  `<a14:imgProps xmlns:a14="${A14_NS}"><a14:imgLayer r:embed="rIdL">` +
  '<a14:imgEffect><a14:brightnessContrast bright="20000"/></a14:imgEffect>' +
  '</a14:imgLayer></a14:imgProps></a:ext></a:extLst></a:blip><a:srcRect/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="685800"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
  '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'

async function wordCorrectedDoc() {
  return buildDocx({
    bodyXml: BRIGHTENED_PICTURE,
    withImage: true,
    extraRels:
      '<Relationship Id="rIdL" Type="http://schemas.microsoft.com/office/2007/relationships/hdphoto" Target="media/original.wdp"/>',
    binaryParts: [
      {
        path: 'word/media/original.wdp',
        base64: TINY_PNG_BASE64,
        extension: 'wdp',
        contentType: 'image/vnd.ms-photo',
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

function selectPicture(editor: Editor) {
  let at = -1
  editor.state.doc.descendants((node, pos) => {
    if (at < 0 && node.type.name === 'docProtected' && node.attrs.blockType === 'image') at = pos
    return at < 0
  })
  expect(at).toBeGreaterThanOrEqual(0)
  editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, at)))
  return at
}

describe('corrections on a picture corrected in Word (undrawable .wdp layer)', () => {
  it('applies a new correction on the current pixels and saves it once', async () => {
    const bytes = await wordCorrectedDoc()
    const parsed = await parseDocx(bytes)
    const block = parsed.blocks[0]!
    // the .wdp layer is not drawable: no original data URL, the file's corrections are recorded
    expect(block.imageLayerDataUrl).toBeUndefined()
    expect(block.pictureFormat?.imgEffects.length).toBe(1)

    const editor = makeEditor(parsed)
    selectPicture(editor)
    const blipBefore = selectedPicture(editor)!.node.attrs.imageDataUrl
    expect(applyPictureFormat(editor, [{ op: 'sharpen', value: 0.5 }])).toBe(true)

    const pic = selectedPicture(editor)!
    // the file's brightness is already in the pixels: only the new sharpen is listed
    expect(pic.format.imgEffects.map((e) => e.n)).toEqual(['a14:sharpenSoften'])
    // the picture as it was becomes the layer for the new correction
    expect(pic.node.attrs.imageLayerDataUrl).toBe(blipBefore)
    expect(pic.format.layerEmbed).toMatch(/^aidocs-new-pic-/)

    const plan = pmDocToSavePlan(editor.getJSON() as never, parsed.blocks)
    const out = await saveDocx(parsed, plan.saveBlocks, {
      ...(plan.newPictures ? { newPictures: plan.newPictures } : {}),
    })
    const zip = await JSZip.loadAsync(out)
    const docXml = await zip.file('word/document.xml')!.async('string')
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
    // brightness is not applied a second time: only sharpen is in the layer's effects
    expect(docXml).toContain('a14:sharpenSoften')
    expect(docXml).not.toContain('brightnessContrast')
    const layerRId = /<a14:imgLayer r:embed="([^"]+)"/.exec(docXml)![1]!
    expect(layerRId).not.toBe('rIdL')
    // the new original layer is a PNG picture, written with an image relationship
    expect(rels).toMatch(new RegExp(`Id="${layerRId}" Type="[^"]*/relationships/image"`))
    const reread = await parseDocx(out)
    expect(reread.blocks[0]!.pictureFormat?.imgEffects.map((e) => e.n)).toEqual([
      'a14:sharpenSoften',
    ])
  })

  it('does not drop the layer or duplicate effects when a non-pixel format changes', async () => {
    const parsed = await parseDocx(await wordCorrectedDoc())
    const editor = makeEditor(parsed)
    selectPicture(editor)
    expect(applyPictureFormat(editor, [{ op: 'lineColor', color: 'FF0000' }])).toBe(true)
    const pic = selectedPicture(editor)!
    expect(pic.format.imgEffects.map((e) => e.n)).toEqual(['a14:brightnessContrast'])
    expect(pic.format.layerEmbed).toBe('rIdL')
    expect(pic.node.attrs.imageLayerDataUrl).toBeNull()
  })

  it('keeps the Word layer on Reset instead of keeping brightened pixels without their layer', async () => {
    const parsed = await parseDocx(await wordCorrectedDoc())
    const editor = makeEditor(parsed)
    selectPicture(editor)
    expect(applyPictureFormat(editor, [{ op: 'reset' }])).toBe(false)
    const pic = selectedPicture(editor)!
    expect(pic.format.imgEffects.map((e) => e.n)).toEqual(['a14:brightnessContrast'])
    expect(pic.format.layerEmbed).toBe('rIdL')
  })
})

describe('formatting a picture inserted in this session', () => {
  function newPictureEditor(parsed: Awaited<ReturnType<typeof parseDocx>>) {
    const editor = makeEditor(parsed)
    const node = editor.state.schema.nodes.docProtected.create({
      docxIndex: null,
      blockType: 'image',
      label: 'Image',
      imageDataUrl: `data:image/png;base64,${TINY_PNG_BASE64}`,
      imageWidthPx: 10,
      imageHeightPx: 10,
      genImage: { base64: TINY_PNG_BASE64, mime: 'image/png', widthPx: 10, heightPx: 10 },
    })
    const at = editor.state.doc.content.size - 1
    editor.view.dispatch(editor.state.tr.insert(at, node))
    let pos = -1
    editor.state.doc.descendants((n, p) => {
      if (pos < 0 && n.type.name === 'docProtected' && n.attrs.blockType === 'image') pos = p
      return pos < 0
    })
    expect(pos).toBeGreaterThanOrEqual(0)
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
    return { editor, pos }
  }

  async function savedDocument(editor: Editor, parsed: Awaited<ReturnType<typeof parseDocx>>) {
    const plan = pmDocToSavePlan(editor.getJSON() as never, parsed.blocks)
    const out = await saveDocx(parsed, plan.saveBlocks, {
      ...(plan.newPictures ? { newPictures: plan.newPictures } : {}),
    })
    const zip = await JSZip.loadAsync(out)
    return {
      out,
      docXml: await zip.file('word/document.xml')!.async('string'),
      rels: await zip.file('word/_rels/document.xml.rels')!.async('string'),
    }
  }

  it('saves a recolour after undo and redo', async () => {
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: '<w:p><w:r><w:t>x</w:t></w:r></w:p>' }),
    )
    const { editor } = newPictureEditor(parsed)
    expect(applyPictureFormat(editor, [{ op: 'recolor', kind: 'grayscale' }])).toBe(true)
    expect((await savedDocument(editor, parsed)).docXml).toContain('grayscl')

    const nodeFormat = (): ReturnType<typeof pictureFormatOf> => {
      let format: ReturnType<typeof pictureFormatOf> = null
      editor.state.doc.descendants((n) => {
        if (n.type.name === 'docProtected')
          format = n.attrs.pictureFormat as ReturnType<typeof pictureFormatOf>
      })
      return format
    }
    editor.commands.undo()
    expect(nodeFormat()).toBeNull()
    editor.commands.redo()
    expect(nodeFormat()?.blipFx).toHaveLength(1)

    const { out, docXml } = await savedDocument(editor, parsed)
    expect(docXml).toContain('grayscl')
    const reread = await parseDocx(out)
    expect(reread.blocks.some((b) => b.pictureFormat?.blipFx.length === 1)).toBe(true)
  })

  it('saves new corrections with the original picture as the layer', async () => {
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: '<w:p><w:r><w:t>x</w:t></w:r></w:p>' }),
    )
    const { editor, pos } = newPictureEditor(parsed)
    expect(applyPictureFormat(editor, [{ op: 'sharpen', value: 0.5 }])).toBe(true)
    const pic = selectedPicture(editor)!
    expect(pic.format.layerEmbed).toMatch(/^aidocs-new-pic-/)
    // what bakePictureCorrections leaves: the corrected bytes in the blip, the original as layer
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(pos, undefined, {
        ...pic.node.attrs,
        pictureBlipToken: 'blip-token',
      }),
    )
    const { out, docXml, rels } = await savedDocument(editor, parsed)
    expect(docXml).toContain('a14:sharpenSoften')
    const layerRId = /<a14:imgLayer r:embed="([^"]+)"/.exec(docXml)![1]!
    expect(rels).toMatch(new RegExp(`Id="${layerRId}" Type="[^"]*/relationships/image"`))
    const reread = await parseDocx(out)
    expect(reread.blocks.some((b) => b.pictureFormat?.imgEffects.length === 1)).toBe(true)
  })
})

describe('dragging a picture paragraph into a line of text', () => {
  it('carries the file corrections, the session format and the original layer', async () => {
    const parsed = await parseDocx(await wordCorrectedDoc())
    const editor = makeEditor(parsed)
    selectPicture(editor)
    applyPictureFormat(editor, [{ op: 'sharpen', value: 0.5 }])
    const before = selectedPicture(editor)!

    // append a text line after the picture and move the picture into it
    const para = editor.state.schema.nodes.docParagraph.create(
      { docxIndex: null },
      editor.state.schema.text('text'),
    )
    editor.view.dispatch(editor.state.tr.insert(editor.state.doc.content.size, para))
    const from = before.pos
    const node = editor.state.doc.nodeAt(from)!
    const into = editor.state.doc.content.size - 1
    const tr = pictureIntoLine(editor.view, from, node, into)
    editor.view.dispatch(tr)

    let run: PmNode | null = null
    editor.state.doc.descendants((n) => {
      if (n.type.name === 'docInlineImage') run = n
    })
    expect(run).not.toBeNull()
    const attrs = (run as unknown as PmNode).attrs
    expect(attrs.fileImgFx).toContain('brightnessContrast')
    expect(attrs.fileFormatKey).toBeTruthy()
    expect(attrs.layerDataUrl).toBe(before.node.attrs.imageLayerDataUrl)
    const format = pictureFormatOf(String(attrs.xml))!
    expect(format.imgEffects.map((e) => e.n)).toEqual(['a14:sharpenSoften'])
    expect(format.imgEffects.map(toXml).join('')).not.toContain('brightnessContrast')
  })
})
