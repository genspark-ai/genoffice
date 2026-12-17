/**
 * A picture in a line of text shows the part of its bitmap the file's crop
 * leaves (a:srcRect, or the VML crop attributes) over the extent the file
 * gives it, wherever the line is drawn; the drawing saves as it was.
 */
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { parseDocx, retargetImageBlip, saveDocx, type Run } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { makeGapHfEl, type HfStripGeom } from '../src/renderer/editor/hf-dom'
import { runPictureCropDecls, runPicturePaintStyle } from '../src/renderer/editor/image-rotation'
import {
  inlineDrawingForNewBytes,
  runPictureShownShare,
  selectedPictureGeometry,
} from '../src/renderer/editor/picture-props'
import { runSpanSpecs } from '../src/renderer/editor/protected-render'

const ALL = '<a:srcRect l="10000" t="20000" r="30000" b="40000"/>'
const ALL_BOX = 'object-view-box:inset(20% 30% 40% 10%)'

const picture = (srcRect: string, frame = 'inline') =>
  `<w:drawing><wp:${frame} distT="0" distB="0" distL="0" distR="0"` +
  (frame === 'anchor'
    ? ' simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
      '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
      '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
    : '>') +
  '<wp:extent cx="952500" cy="476250"/>' +
  (frame === 'anchor' ? '<wp:wrapSquare wrapText="bothSides"/>' : '') +
  '<wp:docPr id="1" name="Picture 1"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr>' +
  `<pic:blipFill><a:blip r:embed="rId10"/>${srcRect}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
  `</a:graphicData></a:graphic></wp:${frame}></w:drawing>`

const VML =
  '<w:pict><v:shape id="_x0000_i1025" style="width:75pt;height:37.5pt">' +
  '<v:imagedata r:id="rId10" o:title="" cropleft=".1" croptop=".2" cropright=".3" cropbottom=".4"/>' +
  '</v:shape></w:pict>'

const amongText = (drawing: string) =>
  `<w:p><w:r><w:t>Before </w:t></w:r><w:r>${drawing}</w:r><w:r><w:t> after.</w:t></w:r></w:p>`

/** the style attribute as the declarations were written */
const styleOf = (el: Element) =>
  (el.getAttribute('style') ?? '').replace(/([:;])\s+/g, '$1').replace(/;$/, '')

async function open(bodyXml: string) {
  const source = await buildDocx({ bodyXml, withImage: true })
  const parsed = await parseDocx(source)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  const img = editor.view.dom.querySelector<HTMLImageElement>('img.doc-inline-img')!
  return { editor, parsed, source, img, style: styleOf(img) }
}

const save = (editor: Editor, parsed: Awaited<ReturnType<typeof parseDocx>>) =>
  saveDocx(parsed, pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks)

describe('runPictureCropDecls', () => {
  const decls = (srcRect: string) => runPictureCropDecls({ xml: picture(srcRect) })

  it('draws the kept window over the extent', () => {
    expect(decls(ALL)).toEqual([ALL_BOX, 'object-fit:fill'])
    expect(decls('<a:srcRect t="25000"/>')[0]).toBe('object-view-box:inset(25% 0% 0% 0%)')
    expect(decls('<a:srcRect l="12345"/>')[0]).toBe('object-view-box:inset(0% 0% 0% 12.345%)')
  })

  it('leaves the share of a negative side empty', () => {
    expect(decls('<a:srcRect l="-25000" b="-25000"/>')[0]).toBe(
      'object-view-box:inset(0% 0% -25% -25%)',
    )
  })

  it('draws nothing once no part of the picture is left', () => {
    const nothing = ['object-fit:none', 'object-position:-100000px -100000px']
    expect(decls('<a:srcRect l="60000" r="60000"/>')).toEqual(nothing)
    expect(decls('<a:srcRect t="120000"/>')).toEqual(nothing)
  })

  it('has nothing to say about an uncropped picture, a new one, or one of layers', () => {
    expect(decls('')).toEqual([])
    expect(runPictureCropDecls({ xml: '' })).toEqual([])
    expect(runPictureCropDecls({ xml: null })).toEqual([])
    expect(runPictureCropDecls({ xml: picture(ALL), layers: [{}] })).toEqual([])
  })

  it('is the same as a style object', () => {
    expect(runPicturePaintStyle({ xml: picture(ALL) })).toEqual({
      objectViewBox: 'inset(20% 30% 40% 10%)',
      objectFit: 'fill',
    })
    expect(runPicturePaintStyle({ xml: picture('') })).toEqual({})
  })
})

describe('a cropped picture in a line of the document', () => {
  it('shows the crop in the box the file gives it', async () => {
    const { editor, img, style } = await open(amongText(picture(ALL)))
    expect(style).toContain(ALL_BOX)
    expect(img.style.width).toBe('100px')
    expect(img.style.height).toBe('50px')
    editor.destroy()
  })

  it('draws an uncropped one as before', async () => {
    const { editor, style } = await open(amongText(picture('')))
    expect(style).not.toContain('object-')
    editor.destroy()
  })

  it('shows the crop of a floating picture of the line', async () => {
    const { editor, style } = await open(amongText(picture(ALL, 'anchor')))
    expect(style).toContain(ALL_BOX)
    expect(style).toContain('width:100px;height:50px')
    editor.destroy()
  })

  it('shows the crop of a VML picture', async () => {
    const { editor, style } = await open(amongText(VML))
    expect(style).toContain(ALL_BOX)
    editor.destroy()
  })

  it('shows it in a table cell', async () => {
    const { editor, style } = await open(
      `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>` +
        `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${amongText(picture(ALL))}</w:tc></w:tr></w:tbl>`,
    )
    expect(style).toContain(ALL_BOX)
    editor.destroy()
  })

  it('saves the file as it was when nothing is edited', async () => {
    const { editor, parsed, source } = await open(amongText(picture(ALL)))
    expect(await save(editor, parsed)).toEqual(source)
    editor.destroy()
  })

  it('keeps the crop through a resize, on the page and in the file', async () => {
    const { editor, parsed, img } = await open(amongText(picture(ALL)))
    let pos = -1
    editor.state.doc.descendants((node, at) => {
      if (node.type.name === 'docInlineImage') pos = at
    })
    const node = editor.state.doc.nodeAt(pos)!
    const tr = editor.state.tr.setNodeMarkup(pos, undefined, {
      ...node.attrs,
      widthPx: 200,
      heightPx: 100,
    })
    editor.view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
    const shown = editor.view.dom.querySelector<HTMLImageElement>('img.doc-inline-img') ?? img
    expect(styleOf(shown)).toContain(ALL_BOX)
    expect(styleOf(shown)).toContain('width:200px;height:100px')
    const reparsed = await parseDocx(await save(editor, parsed))
    const runs = reparsed.blocks.flatMap((block) => ('runs' in block ? (block.runs ?? []) : []))
    const xml = runs.find((run: Run) => run.image)?.image?.xml ?? ''
    expect(xml).toContain(ALL)
    expect(xml).toContain('<wp:extent cx="1905000" cy="952500"/>')
    editor.destroy()
  })
})

describe("a cropped picture's own size", () => {
  const share = (srcRect: string) => runPictureShownShare({ xml: picture(srcRect) })

  it('is the part the crop shows, more than the bitmap where the crop adds space', () => {
    const shown = share(ALL)
    expect(shown.w).toBeCloseTo(0.6)
    expect(shown.h).toBeCloseTo(0.4)
    expect(share('<a:srcRect l="-25000"/>')).toEqual({ w: 1.25, h: 1 })
    expect(share('')).toEqual({ w: 1, h: 1 })
    expect(share('<a:srcRect l="60000" r="60000"/>')).toEqual({ w: 1, h: 1 })
  })

  it('reaches Size and Position with the selected picture', async () => {
    const { editor } = await open(amongText(picture('<a:srcRect l="25000"/>')))
    let pos = -1
    editor.state.doc.descendants((node, at) => {
      if (node.type.name === 'docInlineImage') pos = at
    })
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
    expect(selectedPictureGeometry(editor)).toMatchObject({
      widthPx: 100,
      heightPx: 50,
      shownShare: { w: 0.75, h: 1 },
    })
    editor.destroy()
  })
})

describe('new bytes for a cropped picture', () => {
  const PAIRED = '<a:srcRect l="10000" t="20000" r="30000" b="40000"></a:srcRect>'

  it.each([ALL, PAIRED])('Auto Crop drops the crop with the old bytes: %s', (srcRect) => {
    const drawing = inlineDrawingForNewBytes({ xml: picture(srcRect) })!
    expect(drawing).not.toContain('a:srcRect')
    expect(drawing).not.toContain('r:embed="rId10"')
    expect(runPictureCropDecls({ xml: drawing })).toEqual([])
  })

  it.each([ALL, PAIRED])('Change Picture drops it too: %s', (srcRect) => {
    const drawing = retargetImageBlip(picture(srcRect), 'rId99')
    expect(drawing).toContain('r:embed="rId99"')
    expect(runPictureCropDecls({ xml: drawing })).toEqual([])
  })
})

describe('a cropped picture in a line drawn outside the editor', () => {
  const image = {
    dataUrl: 'data:image/png;base64,AA==',
    widthPx: 100,
    heightPx: 50,
    xml: picture(ALL),
  }

  it('shows the crop in a text box or a table drawn as a block', () => {
    const img = runSpanSpecs({ text: '', image }).find(
      (spec) => Array.isArray(spec) && spec[0] === 'img',
    ) as [string, Record<string, string>]
    expect(img[1].style).toBe(`width:100px;height:50px;${ALL_BOX};object-fit:fill`)
  })

  it('shows the crop in a header or footer', () => {
    const geom: HfStripGeom = {
      pageW: 794,
      pageH: 1123,
      marginLeft: 84,
      marginRight: 84,
      marginTop: 96,
      marginBottom: 96,
      headerStripTop: 47,
      footerDist: 47,
    }
    const el = makeGapHfEl({
      kind: 'header',
      value: { text: '', paras: [{ runs: [{ text: 'Logo ' }, { text: '', image }] }] },
      pageNo: 1,
      pageTotal: 1,
      geom,
    })
    const img = el.querySelector<HTMLImageElement>('img.page-hf-run-img')!
    expect(styleOf(img)).toContain(ALL_BOX)
    expect(img.style.width).toBe('100px')
    expect(img.style.height).toBe('50px')
  })
})
