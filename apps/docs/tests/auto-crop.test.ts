import { Editor } from '@tiptap/core'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { parseDocx, pictureCropOf, saveDocx, setPictureCrop } from '@genoffice/docx-engine'
import { docxWith, para } from '../../../e2e/docs-objects-fixture'
import { autoCropBox, cropWindowBox, cropWindowOf } from '../src/renderer/editor/auto-crop'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

type Rgba = [number, number, number, number]

/** a picture of `bg` with one `fg` rectangle on it */
function picture(
  w: number,
  h: number,
  bg: Rgba,
  fg: Rgba,
  box: { x: number; y: number; w: number; h: number } | null,
) {
  const data = new Uint8ClampedArray(w * h * 4)
  for (let y = 0; y < h; y++)
    for (let x = 0; x < w; x++) {
      const inside = box && x >= box.x && x < box.x + box.w && y >= box.y && y < box.y + box.h
      data.set(inside ? fg : bg, (y * w + x) * 4)
    }
  return data
}

const WHITE: Rgba = [255, 255, 255, 255]
const RED: Rgba = [200, 0, 0, 255]
const CLEAR: Rgba = [0, 0, 0, 0]

describe('autoCropBox', () => {
  it('trims a border of the corner colour', () => {
    const box = { x: 3, y: 2, w: 5, h: 4 }
    expect(autoCropBox(picture(12, 9, WHITE, RED, box), 12, 9)).toEqual(box)
  })

  it('trims a transparent border, whatever colour hides in it', () => {
    const box = { x: 0, y: 4, w: 6, h: 2 }
    expect(autoCropBox(picture(6, 8, CLEAR, RED, box), 6, 8)).toEqual(box)
  })

  it('takes a border that is nearly the corner colour as border', () => {
    const data = picture(8, 8, WHITE, RED, { x: 2, y: 2, w: 4, h: 4 })
    data.set([250, 252, 249, 255], (1 * 8 + 1) * 4)
    expect(autoCropBox(data, 8, 8)).toEqual({ x: 2, y: 2, w: 4, h: 4 })
  })

  it('leaves a picture with no border, or nothing but border, alone', () => {
    expect(autoCropBox(picture(4, 4, WHITE, RED, { x: 0, y: 0, w: 4, h: 4 }), 4, 4)).toBeNull()
    expect(autoCropBox(picture(4, 4, WHITE, RED, null), 4, 4)).toBeNull()
    expect(autoCropBox(new Uint8ClampedArray(0), 0, 0)).toBeNull()
  })
})

describe('cropWindowBox', () => {
  it('is the whole picture when the file does not crop it', () => {
    expect(cropWindowBox(null, 80, 30)).toEqual({ x: 0, y: 0, w: 80, h: 30 })
  })

  it('is the pixels a crop of the file shows', () => {
    expect(cropWindowBox({ l: 0.25, t: 0, r: 0.25, b: 0.1 }, 80, 30)).toEqual({
      x: 20,
      y: 0,
      w: 40,
      h: 27,
    })
  })

  it('is nothing for a crop that reaches outside the picture or leaves none of it', () => {
    expect(cropWindowBox({ l: -0.1, t: 0, r: 0, b: 0 }, 80, 30)).toBeNull()
    expect(cropWindowBox({ l: 0.6, t: 0, r: 0.4, b: 0 }, 80, 30)).toBeNull()
  })
})

describe('cropWindowOf', () => {
  it('is the found box as shares of the whole picture', () => {
    expect(
      cropWindowOf({ x: 10, y: 5, w: 20, h: 15 }, { x: 0, y: 0, w: 80, h: 30 }, 80, 30),
    ).toEqual({ l: 0.125, t: 5 / 30, r: 0.625, b: 1 - 20 / 30 })
  })

  it('counts from the part a crop of the file shows', () => {
    const shown = cropWindowBox({ l: 0.25, t: 0, r: 0.25, b: 0 }, 80, 30)!
    expect(cropWindowOf({ x: 10, y: 5, w: 20, h: 15 }, shown, 80, 30)).toEqual({
      l: 0.375,
      t: 5 / 30,
      r: 0.375,
      b: 1 - 20 / 30,
    })
  })
})

describe('a crop on a picture drawn from an SVG part', () => {
  const SVG =
    '<svg xmlns="http://www.w3.org/2000/svg" width="80" height="30" viewBox="0 0 80 30"><path d="M30 5h20v15H30z"/></svg>'
  const picture =
    '<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
    '<wp:extent cx="1524000" cy="571500"/><wp:docPr id="1" name="Graphic 1"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Graphic 1"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="rIdImg"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">' +
    '<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdSvg"/>' +
    '</a:ext></a:extLst></a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1524000" cy="571500"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'

  async function source(): Promise<Uint8Array> {
    const zip = await JSZip.loadAsync(await docxWith(para('One') + picture + para('Last')))
    zip.file('word/media/image2.svg', SVG)
    const rels = 'word/_rels/document.xml.rels'
    zip.file(
      rels,
      (await zip.file(rels)!.async('string')).replace(
        '</Relationships>',
        '<Relationship Id="rIdSvg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image2.svg"/></Relationships>',
      ),
    )
    const types = '[Content_Types].xml'
    zip.file(
      types,
      (await zip.file(types)!.async('string')).replace(
        '</Types>',
        '<Default Extension="svg" ContentType="image/svg+xml"/></Types>',
      ),
    )
    return new Uint8Array(await zip.generateAsync({ type: 'uint8array' }))
  }

  it('is saved as a:srcRect with the size, and the bitmap and the SVG parts stay as they were', async () => {
    const bytes = await source()
    const parsed = await parseDocx(bytes)
    const element = document.createElement('div')
    document.body.appendChild(element)
    const editor = new Editor({
      element,
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    let at = -1
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name === 'docInlineImage') at = pos
    })
    const node = editor.state.doc.nodeAt(at)!
    expect(node.attrs.vector?.url).toContain('image/svg+xml')
    expect(node.attrs.metafile).toBe(false)
    // a picture in a line of text carries its crop in its drawing
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(at, undefined, {
        ...node.attrs,
        xml: setPictureCrop(String(node.attrs.xml), { l: 0.375, t: 0.2, r: 0.375, b: 0.3 }),
        widthPx: 40,
        heightPx: 30,
      }),
    )
    const saved = await saveDocx(
      parsed,
      pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks,
    )
    const before = await JSZip.loadAsync(bytes)
    const after = await JSZip.loadAsync(saved)
    const xml = await after.file('word/document.xml')!.async('string')
    expect(xml).toContain(
      '</a:blip><a:srcRect l="37500" t="20000" r="37500" b="30000"/><a:stretch>',
    )
    expect(xml).toContain('<wp:extent cx="381000" cy="285750"/>')
    expect(xml).toContain('r:embed="rIdSvg"')
    for (const part of ['word/media/image1.png', 'word/media/image2.svg'])
      expect(await after.file(part)!.async('base64')).toBe(await before.file(part)!.async('base64'))
    expect(Object.keys(after.files).filter((f) => f.startsWith('word/media/'))).toHaveLength(2)

    const again = await parseDocx(saved)
    const image = again.blocks.flatMap((b) => b.runs ?? []).find((r) => r.image)!.image!
    expect(pictureCropOf(image.xml)).toEqual({ l: 0.375, t: 0.2, r: 0.375, b: 0.3 })
    expect(image.vectorUrl).toContain('image/svg+xml')
    expect([image.widthPx, image.heightPx]).toEqual([40, 30])
    editor.destroy()
    element.remove()
  })
})
