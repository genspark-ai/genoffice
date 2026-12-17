/**
 * Auto Crop on a picture in a line of text that the file draws from an EMF /
 * WMF or an SVG part: the part stays and the crop goes into the drawing, as
 * for a picture alone in its paragraph. A bitmap picture takes new bytes.
 */
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import JSZip from 'jszip'
import { describe, expect, it, vi } from 'vitest'
import { parseDocx, saveDocx, type Run } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { autoCropSelectedPicture } from '../src/renderer/editor/picture-props'

vi.mock('../../../packages/docx-engine/src/vendor/emf-converter/index.mjs', () => ({
  convertEmfToDataUrl: vi.fn(async () => 'data:image/png;base64,EMFPNG'),
  convertWmfToDataUrl: vi.fn(async () => 'data:image/png;base64,WMFPNG'),
}))

const WINDOW = { l: 0.25, t: 0.1, r: 0.25, b: 0.4 }

vi.mock('../src/renderer/editor/auto-crop', async (original) => ({
  ...(await original<typeof import('../src/renderer/editor/auto-crop')>()),
  autoCropDataUrl: vi.fn(async () => ({
    dataUrl: 'data:image/png;base64,CROPPED',
    box: { x: 20, y: 4, w: 40, h: 20 },
    width: 80,
    height: 40,
    window: WINDOW,
  })),
}))

const EMF_BASE64 = Buffer.from('not-a-real-emf-payload').toString('base64')
const EMF_REL =
  '<Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.emf"/>'
const EMF_PART = {
  path: 'word/media/image1.emf',
  base64: EMF_BASE64,
  extension: 'emf',
  contentType: 'image/x-emf',
}

const picture = (stretch = '<a:fillRect/>') =>
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  '<wp:extent cx="952500" cy="476250"/><wp:docPr id="1" name="Picture 1"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr>' +
  `<pic:blipFill><a:blip r:embed="rId10"/><a:stretch>${stretch}</a:stretch></pic:blipFill>` +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
  '</a:graphicData></a:graphic></wp:inline></w:drawing>'

const amongText = (drawing: string) =>
  `<w:p><w:r><w:t>Before</w:t></w:r><w:r>${drawing}</w:r><w:r><w:t>after.</w:t></w:r></w:p>`

async function open(source: Uint8Array) {
  const parsed = await parseDocx(source)
  const element = document.createElement('div')
  document.body.appendChild(element)
  const editor = new Editor({
    element,
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  let pos = -1
  editor.state.doc.descendants((node, at) => {
    if (node.type.name === 'docInlineImage') pos = at
  })
  editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
  const save = () =>
    saveDocx(parsed, pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks)
  const close = () => {
    editor.destroy()
    element.remove()
  }
  return { editor, pos, save, close }
}

const emfSource = (stretch?: string) =>
  buildDocx({
    bodyXml: amongText(picture(stretch)),
    extraRels: EMF_REL,
    binaryParts: [EMF_PART],
  })

describe('Auto Crop on a metafile picture in a line of text', () => {
  it('writes the crop and the size into the drawing and keeps the EMF part', async () => {
    const source = await emfSource()
    const { editor, pos, save, close } = await open(source)
    expect(editor.state.doc.nodeAt(pos)!.attrs.metafile).toBe(true)
    expect(await autoCropSelectedPicture(editor)).toBe(true)

    const attrs = editor.state.doc.nodeAt(pos)!.attrs
    expect(attrs.dataUrl).toBe('data:image/png;base64,EMFPNG')
    expect(attrs.metafile).toBe(true)
    expect(attrs.xml).toContain('r:embed="rId10"')
    expect(attrs.xml).toContain(
      '<a:blip r:embed="rId10"/><a:srcRect l="25000" t="10000" r="25000" b="40000"/><a:stretch>',
    )
    expect([attrs.widthPx, attrs.heightPx]).toEqual([50, 25])
    const img = editor.view.dom.querySelector<HTMLImageElement>('img.doc-inline-img')!
    expect(img.getAttribute('style')).toContain('object-view-box')
    expect(editor.state.selection).toBeInstanceOf(NodeSelection)

    const saved = await save()
    const before = await JSZip.loadAsync(source)
    const after = await JSZip.loadAsync(saved)
    const media = (zip: JSZip) => Object.keys(zip.files).filter((f) => /^word\/media\/./.test(f))
    expect(media(after)).toEqual(media(before))
    expect(await after.file('word/media/image1.emf')!.async('base64')).toBe(EMF_BASE64)
    const xml = await after.file('word/document.xml')!.async('string')
    expect(xml).toContain('<a:srcRect l="25000" t="10000" r="25000" b="40000"/>')
    expect(xml).toContain('<wp:extent cx="476250" cy="238125"/>')

    const again = await parseDocx(saved)
    const runs = again.blocks.flatMap((b) => ('runs' in b ? (b.runs ?? []) : []))
    const image = runs.find((run: Run) => run.image)?.image
    expect(image?.metafile).toBe(true)
    expect([image?.widthPx, image?.heightPx]).toEqual([50, 25])
    close()
  })

  it('gives a metafile with a fill placement new bytes, as the picture block does', async () => {
    const { editor, pos, close } = await open(await emfSource('<a:fillRect l="10000"/>'))
    expect(await autoCropSelectedPicture(editor)).toBe(true)
    const attrs = editor.state.doc.nodeAt(pos)!.attrs
    expect(attrs.dataUrl).toBe('data:image/png;base64,CROPPED')
    expect(attrs.metafile).toBe(false)
    expect(attrs.fillRect).toBeNull()
    expect(attrs.xml).toContain('<a:fillRect/>')
    expect(attrs.xml).not.toContain('r:embed="rId10"')
    close()
  })
})

describe('Auto Crop on a bitmap picture in a line of text', () => {
  it('still takes the cropped bytes', async () => {
    const { editor, pos, close } = await open(
      await buildDocx({ bodyXml: amongText(picture()), withImage: true }),
    )
    expect(editor.state.doc.nodeAt(pos)!.attrs.metafile).toBe(false)
    expect(await autoCropSelectedPicture(editor)).toBe(true)
    const attrs = editor.state.doc.nodeAt(pos)!.attrs
    expect(attrs.dataUrl).toBe('data:image/png;base64,CROPPED')
    expect(attrs.xml).not.toContain('a:srcRect')
    expect(attrs.xml).not.toContain('r:embed="rId10"')
    expect([attrs.widthPx, attrs.heightPx]).toEqual([50, 25])
    close()
  })
})
