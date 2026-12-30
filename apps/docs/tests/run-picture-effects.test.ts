/**
 * A picture in a line of text shows the recolor (a:lum / a:grayscl /
 * a:biLevel) and the fill placement (a:fillRect) its file gives it, wherever
 * the line is drawn, like a picture alone in its paragraph; the drawing saves
 * as it was.
 */
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { parseDocx, saveDocx, type Run } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import {
  blocksToPmDoc,
  inlineToRuns,
  pmDocToSavePlan,
  type PmNode,
} from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { makeGapHfEl, type HfStripGeom } from '../src/renderer/editor/hf-dom'
import {
  pictureFilterCss,
  pictureWindowBox,
  runPicturePaintDecls,
  runPicturePaintStyle,
} from '../src/renderer/editor/image-rotation'
import { replaceSelectedPictureBytes } from '../src/renderer/editor/picture-bytes'
import { runSpanSpecs } from '../src/renderer/editor/protected-render'

const LUM = '<a:lum bright="20000" contrast="-20000"/>'
const FILL = '<a:fillRect l="10000" t="-25000" r="10000" b="-25000"/>'
const FILL_BOX = 'object-view-box:inset(16.667% -12.5% 16.667% -12.5%)'
const EFFECTS = { bright: 0.2, contrast: -0.2 }
const FILL_RECT = { l: 0.1, t: -0.25, r: 0.1, b: -0.25 }

const picture = (blipInner: string, fillRect = '<a:fillRect/>', srcRect = '') =>
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  '<wp:extent cx="952500" cy="476250"/><wp:docPr id="1" name="Picture 1"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr>' +
  `<pic:blipFill><a:blip r:embed="rId10">${blipInner}</a:blip>${srcRect}<a:stretch>${fillRect}</a:stretch></pic:blipFill>` +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
  '</a:graphicData></a:graphic></wp:inline></w:drawing>'

const amongText = (drawing: string) =>
  `<w:p><w:r><w:t>Before </w:t></w:r><w:r>${drawing}</w:r><w:r><w:t> after.</w:t></w:r></w:p>`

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
  let pos = -1
  editor.state.doc.descendants((node, at) => {
    if (node.type.name === 'docInlineImage') pos = at
  })
  return { editor, parsed, source, img, pos, style: styleOf(img) }
}

const save = (editor: Editor, parsed: Awaited<ReturnType<typeof parseDocx>>) =>
  saveDocx(parsed, pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks)

describe('runPicturePaintDecls', () => {
  it('lays the picture into the inset part of its box, bleeding where the side is negative', () => {
    expect(runPicturePaintDecls({ xml: '', fillRect: FILL_RECT })).toEqual([
      FILL_BOX,
      'object-fit:fill',
    ])
    expect(runPicturePaintDecls({ fillRect: { l: 0.1, t: 0, r: 0, b: 0 } })[0]).toBe(
      'object-view-box:inset(0% 0% 0% -11.111%)',
    )
  })

  it('places the picture where the picture block places it', () => {
    const box = pictureWindowBox(null, FILL_RECT, 100, 50)!
    expect(box).toEqual({ sw: 80, sh: 75, dx: 10, dy: -12.5 })
    const [top, right, bottom, left] = /inset\(([^)]*)\)/
      .exec(FILL_BOX)![1]
      .split(' ')
      .map((v) => parseFloat(v) / 100)
    expect(-left * box.sw).toBeCloseTo(box.dx, 2)
    expect(-top * box.sh).toBeCloseTo(box.dy, 2)
    expect(box.sw * (1 - left - right)).toBeCloseTo(100, 2)
    expect(box.sh * (1 - top - bottom)).toBeCloseTo(50, 2)
  })

  it('draws nothing once the placement leaves the picture no room', () => {
    expect(runPicturePaintDecls({ fillRect: { l: 0.6, t: 0, r: 0.6, b: 0 } })).toEqual([
      'object-fit:none',
      'object-position:-100000px -100000px',
    ])
  })

  it('lets the crop of the file win over its fill placement', () => {
    const xml = picture('', FILL, '<a:srcRect l="25000"/>')
    expect(runPicturePaintDecls({ xml, fillRect: FILL_RECT })[0]).toBe(
      'object-view-box:inset(0% 0% 0% 25%)',
    )
  })

  it('adds the recolor filter of the picture block', () => {
    expect(runPicturePaintDecls({ effects: EFFECTS })).toEqual([pictureFilterCss(EFFECTS)])
    expect(runPicturePaintDecls({ effects: { grayscale: true }, fillRect: FILL_RECT })).toEqual([
      FILL_BOX,
      'object-fit:fill',
      'filter:grayscale(1)',
    ])
  })

  it('has nothing to say about a plain picture or one of layers', () => {
    expect(runPicturePaintDecls({ xml: picture('') })).toEqual([])
    expect(runPicturePaintDecls({ effects: EFFECTS, fillRect: FILL_RECT, layers: [{}] })).toEqual(
      [],
    )
  })

  it('is the same as a style object', () => {
    expect(runPicturePaintStyle({ effects: { grayscale: true }, fillRect: FILL_RECT })).toEqual({
      objectViewBox: 'inset(16.667% -12.5% 16.667% -12.5%)',
      objectFit: 'fill',
      filter: 'grayscale(1)',
    })
  })
})

describe('a recolored picture in a line of the document', () => {
  it('is drawn with the filter and the fill placement in the box the file gives it', async () => {
    const { editor, img, style, pos } = await open(amongText(picture(LUM, FILL)))
    expect(editor.state.doc.nodeAt(pos)!.attrs).toMatchObject({
      effects: EFFECTS,
      fillRect: FILL_RECT,
      metafile: false,
    })
    expect(style).toContain(pictureFilterCss(EFFECTS))
    expect(style).toContain(FILL_BOX)
    expect(img.style.width).toBe('100px')
    expect(img.style.height).toBe('50px')
    editor.destroy()
  })

  it('draws a plain one as before', async () => {
    const { editor, style } = await open(amongText(picture('')))
    expect(style).not.toContain('filter')
    expect(style).not.toContain('object-')
    editor.destroy()
  })

  it('is drawn the same in a table cell', async () => {
    const { editor, style } = await open(
      `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>` +
        `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${amongText(picture('<a:grayscl/>', FILL))}</w:tc></w:tr></w:tbl>`,
    )
    expect(style).toContain('filter:grayscale(1)')
    expect(style).toContain(FILL_BOX)
    editor.destroy()
  })

  it('saves the file as it was when nothing is edited', async () => {
    const { editor, parsed, source } = await open(amongText(picture(LUM, FILL)))
    expect(await save(editor, parsed)).toEqual(source)
    editor.destroy()
  })

  it('keeps both through a resize, on the page and in the file', async () => {
    const { editor, parsed, pos } = await open(amongText(picture(LUM, FILL)))
    const node = editor.state.doc.nodeAt(pos)!
    const tr = editor.state.tr.setNodeMarkup(pos, undefined, {
      ...node.attrs,
      widthPx: 200,
      heightPx: 100,
    })
    editor.view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
    const shown = styleOf(editor.view.dom.querySelector('img.doc-inline-img')!)
    expect(shown).toContain(pictureFilterCss(EFFECTS))
    expect(shown).toContain(FILL_BOX)
    const reparsed = await parseDocx(await save(editor, parsed))
    const runs = reparsed.blocks.flatMap((block) => ('runs' in block ? (block.runs ?? []) : []))
    const image = runs.find((run: Run) => run.image)?.image
    expect(image?.xml).toContain(LUM)
    expect(image?.xml).toContain(FILL)
    expect(image?.effects).toEqual(EFFECTS)
    expect(image?.fillRect).toEqual(FILL_RECT)
    editor.destroy()
  })

  it('hands both back to the run the save and the other views read', async () => {
    const { editor } = await open(amongText(picture(LUM, FILL)))
    const para = (editor.getJSON() as PmNode).content![0]
    const image = inlineToRuns(para.content ?? []).find((run) => run.image)?.image
    expect(image?.effects).toEqual(EFFECTS)
    expect(image?.fillRect).toEqual(FILL_RECT)
    editor.destroy()
  })
})

describe('a recolored picture in a line drawn outside the editor', () => {
  const image = {
    dataUrl: 'data:image/png;base64,AA==',
    widthPx: 100,
    heightPx: 50,
    xml: picture(LUM, FILL),
    effects: EFFECTS,
    fillRect: FILL_RECT,
  }

  it('is drawn the same in a text box or a table drawn as a block', () => {
    const img = runSpanSpecs({ text: '', image }).find(
      (spec) => Array.isArray(spec) && spec[0] === 'img',
    ) as [string, Record<string, string>]
    expect(img[1].style).toBe(
      `width:100px;height:50px;${FILL_BOX};object-fit:fill;${pictureFilterCss(EFFECTS)}`,
    )
  })

  it('is drawn the same in a header or footer', () => {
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
    expect(styleOf(img)).toContain(FILL_BOX)
    expect(img.style.filter).toContain('contrast(')
    expect(img.style.width).toBe('100px')
  })
})

describe('a recolored picture alone in its paragraph moved into a line of text', () => {
  it('keeps its recolor and its fill placement on the page', async () => {
    const { editor, pos } = await open(
      `<w:p><w:r><w:t>Line</w:t></w:r></w:p><w:p><w:r>${picture(LUM, FILL)}</w:r></w:p>`,
    )
    const alone = editor.state.doc.nodeAt(pos)!
    expect(editor.state.doc.child(1).childCount).toBe(1)
    expect(alone.attrs.effects).toEqual(EFFECTS)
    expect(alone.attrs.fillRect).toEqual(FILL_RECT)
    const before = styleOf(editor.view.dom.querySelector('img.doc-inline-img')!)
    expect(before).toContain(pictureFilterCss(EFFECTS))
    expect(before).toContain(FILL_BOX)

    // jsdom has no hit testing: the drop is between "Li" and "ne"
    ;(document as { caretRangeFromPoint?: unknown }).caretRangeFromPoint ??= () => null
    ;(document as { elementsFromPoint?: unknown }).elementsFromPoint ??= () => []
    const img = (editor.view.nodeDOM(pos) as HTMLElement).querySelector('img')!
    img.getBoundingClientRect = () => new DOMRect(200, 100, 100, 100)
    editor.view.posAtCoords = () => ({ pos: 3, inside: -1 })
    editor.view.coordsAtPos = () => ({ left: 160, right: 160, top: 40, bottom: 56 })
    img.dispatchEvent(
      new MouseEvent('mousedown', {
        bubbles: true,
        cancelable: true,
        button: 0,
        clientX: 250,
        clientY: 150,
      }),
    )
    window.dispatchEvent(new MouseEvent('mousemove', { clientX: 160, clientY: 48 }))
    window.dispatchEvent(new MouseEvent('mouseup', { clientX: 160, clientY: 48 }))

    const line = editor.state.doc.child(0)
    expect(line.content.content.map((n) => n.text ?? n.type.name)).toEqual([
      'Li',
      'docInlineImage',
      'ne',
    ])
    expect(line.child(1).eq(alone)).toBe(true)
    expect(editor.state.doc.child(1).content.size).toBe(0)
    const style = styleOf(editor.view.dom.querySelector('img.doc-inline-img')!)
    expect(style).toContain(pictureFilterCss(EFFECTS))
    expect(style).toContain(FILL_BOX)
    editor.destroy()
  })
})

describe('new bytes for a picture with a fill placement', () => {
  it('Change Picture resets the placement on the page with the one in the drawing', async () => {
    const { editor, pos } = await open(amongText(picture(LUM, FILL)))
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
    const OriginalImage = globalThis.Image
    globalThis.Image = class {
      onload: (() => void) | null = null
      naturalWidth = 40
      naturalHeight = 20
      set src(_: string) {
        queueMicrotask(() => this.onload?.())
      }
    } as never
    try {
      await replaceSelectedPictureBytes(editor, 'data:image/png;base64,AAAA')
    } finally {
      globalThis.Image = OriginalImage
    }
    const attrs = editor.state.doc.nodeAt(pos)!.attrs
    expect(attrs.dataUrl).toBe('data:image/png;base64,AAAA')
    expect(attrs.fillRect).toBeNull()
    expect(attrs.xml).toContain('<a:fillRect/>')
    expect(attrs.effects).toEqual(EFFECTS)
    expect(attrs.xml).toContain(LUM)
    const style = styleOf(editor.view.dom.querySelector('img.doc-inline-img')!)
    expect(style).not.toContain('object-view-box')
    expect(style).toContain(pictureFilterCss(EFFECTS))
    editor.destroy()
  })
})
