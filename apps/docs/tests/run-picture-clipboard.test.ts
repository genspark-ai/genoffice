/**
 * Copy, cut and paste of a picture in a line of text: alone or among text it
 * comes back with its bytes, size, turn, crop, recolor, outline and
 * alternative text, as a picture of its own in the file. Selected alone it
 * also goes to the clipboard as a native image, like a picture block.
 */
import { Editor } from '@tiptap/core'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import JSZip from 'jszip'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { lazyMediaUrl, parseDocx, pictureCropOf, saveDocx, type Run } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { copyImageDisplaySize } from '../src/main/copy-image-guard'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  pastedRunPictureAttrs,
  runPictureClipboardMeta,
} from '../src/renderer/editor/run-picture-clipboard'
import { MAX_COPY_IMAGE_META_CHARS } from '../src/shared/ipc'

const picture = (extra = '') =>
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  '<wp:extent cx="952500" cy="476250"/><wp:docPr id="7" name="Picture 1" descr="A logo"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture 1">${extra}</pic:cNvPr><pic:cNvPicPr/></pic:nvPicPr>` +
  '<pic:blipFill><a:blip r:embed="rId10"><a:grayscl/></a:blip><a:srcRect l="10000"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm rot="5400000" flipH="1"><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  '<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></pic:spPr></pic:pic>' +
  '</a:graphicData></a:graphic></wp:inline></w:drawing>'

const body = (drawing = picture()) =>
  `<w:p><w:r><w:t>Before</w:t></w:r><w:r>${drawing}</w:r><w:r><w:t>after.</w:t></w:r></w:p>` +
  '<w:p><w:r><w:t>Target</w:t></w:r></w:p>'

const pictures = (editor: Editor) => {
  const found: { pos: number; node: ReturnType<Editor['state']['doc']['nodeAt']> }[] = []
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name === 'docInlineImage') found.push({ pos, node })
  })
  return found
}

async function open(bodyXml = body()) {
  const source = await buildDocx({ bodyXml, withImage: true })
  const parsed = await parseDocx(source)
  const element = document.createElement('div')
  document.body.appendChild(element)
  const editor = new Editor({
    element,
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  const pos = pictures(editor)[0].pos
  const select = (alone: boolean) =>
    editor.view.dispatch(
      editor.state.tr.setSelection(
        alone
          ? NodeSelection.create(editor.state.doc, pos)
          : TextSelection.create(editor.state.doc, pos - 3, pos + 4),
      ),
    )
  const copiedHtml = () =>
    editor.view.serializeForClipboard(editor.state.selection.content()).dom.innerHTML
  const pasteAtEnd = (html: string) => {
    const end = editor.state.doc.content.size - 1
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, end)))
    editor.view.pasteHTML(html, new Event('paste') as ClipboardEvent)
  }
  const save = () => {
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    return saveDocx(parsed, plan.saveBlocks, { newPictures: plan.newPictures })
  }
  const close = () => {
    editor.destroy()
    element.remove()
  }
  return { editor, pos, select, copiedHtml, pasteAtEnd, save, close }
}

const styleOf = (el: Element) =>
  (el.getAttribute('style') ?? '').replace(/([:;])\s+/g, '$1').replace(/;$/, '')

afterEach(() => {
  delete (window as { desktop?: unknown }).desktop
})

describe('a copied picture in a line of text, pasted', () => {
  it.each([
    ['alone', true],
    ['in the middle of text', false],
  ])('comes back whole when it was selected %s', async (_name, alone) => {
    const { editor, select, copiedHtml, pasteAtEnd, close } = await open()
    const source = pictures(editor)[0].node!
    select(alone)
    pasteAtEnd(copiedHtml())
    const all = pictures(editor)
    expect(all).toHaveLength(2)
    expect(editor.state.doc.childCount).toBe(2)
    const a = all[1].node!.attrs
    expect(a.dataUrl).toBe(source.attrs.dataUrl)
    expect(a.dataUrl).toMatch(/^data:image\/png;base64,/)
    expect([a.widthPx, a.heightPx]).toEqual([100, 50])
    expect([a.rotDeg, a.flipH, a.flipV]).toEqual([90, true, false])
    expect(a.border).toEqual({ color: 'FF0000', widthPt: 1 })
    expect(a.effects).toEqual({ grayscale: true })
    expect(pictureCropOf(a.xml)).toEqual({ l: 0.1, t: 0, r: 0, b: 0 })
    expect(a.xml).toContain('descr="A logo"')
    expect(a.xml).not.toContain('r:embed="rId10"')
    expect(a.xml).not.toContain('<wp:docPr id="7"')
    expect(a.metafile).toBe(false)
    const imgs = editor.view.dom.querySelectorAll('img.doc-inline-img')
    expect(styleOf(imgs[1])).toBe(styleOf(imgs[0]))
    expect(imgs[1].getAttribute('src')).toBe(imgs[0].getAttribute('src'))
    if (!alone) expect(editor.state.doc.lastChild!.textContent).toBe('Targetoreaft')
    close()
  })

  it('is saved as a picture of its own beside the first', async () => {
    const { select, copiedHtml, pasteAtEnd, save, close } = await open()
    select(true)
    pasteAtEnd(copiedHtml())
    const saved = await save()
    const zip = await JSZip.loadAsync(saved)
    const xml = await zip.file('word/document.xml')!.async('string')
    const ids = [...xml.matchAll(/<wp:docPr\b[^>]*?\sid="(\d+)"/g)].map((m) => m[1])
    expect(ids).toHaveLength(2)
    expect(new Set(ids).size).toBe(2)
    const embeds = [...xml.matchAll(/<a:blip\b[^>]*\br:embed="([^"]+)"/g)].map((m) => m[1])
    expect(new Set(embeds).size).toBe(2)
    expect(Object.keys(zip.files).filter((f) => /^word\/media\/./.test(f))).toHaveLength(2)
    expect(xml.match(/<a:srcRect l="10000"\/>/g)).toHaveLength(2)

    const again = await parseDocx(saved)
    const images = again.blocks
      .flatMap((b) => ('runs' in b ? (b.runs ?? []) : []))
      .filter((run: Run) => run.image)
      .map((run: Run) => run.image!)
    expect(images).toHaveLength(2)
    for (const image of images) {
      expect(image.dataUrl).toMatch(/^data:image\/png;base64,/)
      expect(image.effects).toEqual({ grayscale: true })
      expect(image.border).toEqual({ color: 'FF0000', widthPt: 1 })
      expect([image.rotDeg, image.flipH]).toEqual([90, true])
      expect([image.widthPx, image.heightPx]).toEqual([100, 50])
    }
    close()
  })

  it('leaves the page elements without the clipboard payload', async () => {
    const { editor, select, copiedHtml, close } = await open()
    select(false)
    expect(copiedHtml()).toContain('data-image-meta')
    expect(editor.view.dom.querySelector('[data-image-meta]')).toBeNull()
    close()
  })
})

describe('a picture in a line of text selected alone, copied or cut', () => {
  const bridge = () => {
    const copyImageToClipboard = vi.fn(async (_dataUrl: string, _meta?: string) => true)
    ;(window as { desktop?: unknown }).desktop = { copyImageToClipboard }
    return copyImageToClipboard
  }
  // the markup the main process writes beside the native image
  const bridgeHtml = (dataUrl: string, meta: string) => {
    const size = copyImageDisplaySize(meta)
    const escaped = meta.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')
    return `<img src="${dataUrl}" width="${size.width}" height="${size.height}" data-image-meta="${escaped}">`
  }

  it('hands the clipboard bridge its bytes and its drawing, and pastes back in the line', async () => {
    const copy = bridge()
    const { editor, select, pasteAtEnd, close } = await open()
    select(true)
    const event = new Event('copy', { cancelable: true })
    editor.view.dom.dispatchEvent(event)
    expect(event.defaultPrevented).toBe(true)
    expect(copy).toHaveBeenCalledTimes(1)
    const [dataUrl, meta] = copy.mock.calls[0]
    expect(dataUrl).toBe(pictures(editor)[0].node!.attrs.dataUrl)
    expect(copyImageDisplaySize(meta)).toEqual({ width: 100, height: 50 })

    pasteAtEnd(bridgeHtml(dataUrl, meta!))
    expect(editor.state.doc.childCount).toBe(2)
    let blocks = 0
    editor.state.doc.descendants((node) => {
      if (node.type.name === 'docProtected') blocks++
    })
    expect(blocks).toBe(0)
    const pasted = pictures(editor)[1].node!.attrs
    expect(pasted.dataUrl).toBe(dataUrl)
    expect([pasted.widthPx, pasted.heightPx, pasted.rotDeg, pasted.flipH]).toEqual([
      100,
      50,
      90,
      true,
    ])
    expect(pasted.effects).toEqual({ grayscale: true })
    expect(pictureCropOf(pasted.xml)).toEqual({ l: 0.1, t: 0, r: 0, b: 0 })
    close()
  })

  it('cut takes the picture out once the clipboard has it', async () => {
    const copy = bridge()
    const { editor, select, close } = await open()
    select(true)
    editor.view.dom.dispatchEvent(new Event('cut', { cancelable: true }))
    expect(pictures(editor)).toHaveLength(1)
    await copy.mock.results[0].value
    await Promise.resolve()
    expect(pictures(editor)).toHaveLength(0)
    expect(editor.state.doc.firstChild!.textContent).toBe('Beforeafter.')
    close()
  })

  it('keeps the markup copy where there is no bridge', async () => {
    const { editor, select, close } = await open()
    select(true)
    const setData = vi.fn()
    const event = Object.assign(new Event('copy', { cancelable: true }), {
      clipboardData: { clearData: () => {}, setData },
    })
    editor.view.dom.dispatchEvent(event)
    const html = setData.mock.calls.find(([type]) => type === 'text/html')?.[1] as string
    expect(html).toContain('data-inline-image')
    expect(html).toContain('data-image-meta')
    close()
  })

  it('still pastes the copy of a floating picture block as a picture block', async () => {
    const { editor, pasteAtEnd, close } = await open()
    const dataUrl = pictures(editor)[0].node!.attrs.dataUrl as string
    const meta = { imageWidthPx: 80, imageHeightPx: 40, imageWrap: 'square' }
    pasteAtEnd(bridgeHtml(dataUrl, JSON.stringify(meta)))
    expect(pictures(editor)).toHaveLength(1)
    let block: PmNode['attrs'] | null = null
    editor.state.doc.descendants((node) => {
      if (node.type.name === 'docProtected') block = node.attrs
    })
    expect(block).toMatchObject({ blockType: 'image', ...meta })
    close()
  })

  it('pastes a bitmap that names no wrap into the line, at the size it states', async () => {
    const { editor, pasteAtEnd, close } = await open()
    const dataUrl = pictures(editor)[0].node!.attrs.dataUrl as string
    pasteAtEnd(bridgeHtml(dataUrl, JSON.stringify({ imageWidthPx: 80, imageHeightPx: 40 })))
    expect(editor.state.doc.childCount).toBe(2)
    let blocks = 0
    editor.state.doc.descendants((node) => {
      if (node.type.name === 'docProtected') blocks++
    })
    expect(blocks).toBe(0)
    const all = pictures(editor)
    expect(all).toHaveLength(2)
    expect(all[1].node!.attrs).toMatchObject({ dataUrl, widthPx: 80, heightPx: 40 })
    const target = editor.state.doc.child(1)
    expect(target.textContent).toBe('Target')
    expect(target.lastChild?.type.name).toBe('docInlineImage')
    close()
  })
})

describe('a lazily served picture copied with the text around it', () => {
  const RASTER = 'data:image/png;base64,UkFTVA=='
  const lazy = lazyMediaUrl('a'.repeat(64), 'word/media/image1.emf')

  async function copyLazy(fetched: Promise<Response>, vector: unknown = null) {
    vi.stubGlobal('fetch', () => fetched)
    vi.spyOn(HTMLImageElement.prototype, 'naturalWidth', 'get').mockReturnValue(10)
    vi.spyOn(HTMLImageElement.prototype, 'naturalHeight', 'get').mockReturnValue(10)
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
      drawImage: () => {},
    } as never)
    vi.spyOn(HTMLCanvasElement.prototype, 'toDataURL').mockReturnValue(RASTER)
    const opened = await open()
    const { editor, pos } = opened
    const attrs = editor.state.doc.nodeAt(pos)!.attrs
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(pos, undefined, { ...attrs, dataUrl: lazy, vector }),
    )
    opened.select(false)
    return { ...opened, html: opened.copiedHtml() }
  }

  afterEach(() => {
    vi.unstubAllGlobals()
    vi.restoreAllMocks()
  })

  it('pastes before its bytes are read, from what the page shows', async () => {
    const { editor, html, pasteAtEnd, close } = await copyLazy(new Promise(() => {}))
    pasteAtEnd(html)
    expect(pictures(editor).map((p) => p.node!.attrs.dataUrl)).toEqual([lazy, RASTER])
    close()
  })

  it('finds the page element of a picture drawn from its vector', async () => {
    const vector = { url: 'data:image/svg+xml;base64,PHN2Zy8+', for: lazy }
    const { editor, html, pasteAtEnd, close } = await copyLazy(new Promise(() => {}), vector)
    pasteAtEnd(html)
    expect(pictures(editor)[1].node!.attrs.dataUrl).toBe(RASTER)
    close()
  })

  it('pastes bytes a save cannot write as what the page shows', async () => {
    const emf = { blob: async () => ({ type: 'image/x-emf' }) } as Response
    const { editor, html, pasteAtEnd, close } = await copyLazy(Promise.resolve(emf))
    await new Promise((done) => setTimeout(done, 0))
    editor.view.dom.querySelectorAll('img.doc-inline-img').forEach((img) => img.remove())
    pasteAtEnd(html)
    expect(pictures(editor)[1].node!.attrs.dataUrl).toBe(RASTER)
    close()
  })
})

describe('what a pasted picture may bring along', () => {
  const PNG = 'data:image/png;base64,AAAA'
  const img = (attrs: Record<string, string>) => {
    const el = document.createElement('img')
    for (const [name, value] of Object.entries(attrs)) el.setAttribute(name, value)
    return el
  }
  const withMeta = (runPicture: Record<string, unknown>, src = PNG) =>
    pastedRunPictureAttrs(
      img({ 'data-inline-image': '1', src, 'data-image-meta': JSON.stringify({ runPicture }) }),
    )
  const full = { xml: picture(), border: { color: 'FF0000', widthPt: 1 }, effects: { bright: 0.2 } }

  it('takes the drawing of one picture whose only relationship is its bytes', () => {
    const attrs = withMeta(full) as Record<string, unknown>
    expect(String(attrs.xml)).toContain('<a:srcRect l="10000"/>')
    expect(attrs.border).toEqual(full.border)
    expect(attrs.effects).toEqual(full.effects)
  })

  it('takes a duotone only as two hex colours', () => {
    const duotone = ['#5C3A1E', '#FFFFFF']
    const kept = withMeta({ ...full, effects: { duotone } }) as Record<string, unknown>
    expect(kept.effects).toEqual({ duotone })
    const bad = withMeta({
      ...full,
      effects: { duotone: ['#5C3A1E', 'url(x)'] },
    }) as Record<string, unknown>
    expect(bad.effects ?? null).toBeNull()
  })

  it.each([
    ['a second relationship', picture('<a:hlinkClick r:id="rId4"/>')],
    ['markup of the text around it', picture().replace('</w:drawing>', '<w:r/></w:drawing>')],
    ['something that is no drawing', '<w:r><w:instrText>x</w:instrText></w:r>'],
    ['markup that does not close', picture().replace('</pic:pic>', '')],
  ])('leaves a plain picture for a drawing with %s', (_name, xml) => {
    const attrs = withMeta({ ...full, xml, widthPx: 100, heightPx: 50, rotDeg: 90 }) as Record<
      string,
      unknown
    >
    expect(attrs).toMatchObject({ dataUrl: PNG, xml: '', widthPx: 100, heightPx: 50, rotDeg: 90 })
    expect(attrs.border).toBeUndefined()
    expect(attrs.effects).toBeUndefined()
  })

  it('keeps run properties that are one well-formed w:rPr and drops any other', () => {
    const rPr = '<w:rPr><w:noProof/></w:rPr>'
    expect(withMeta({ ...full, rawRPr: rPr })).toMatchObject({ rawRPr: rPr })
    for (const bad of ['<w:rPr><w:noProof></w:rPr>', '<w:rPr/></w:r><w:r><w:t>x</w:t>'])
      expect(withMeta({ ...full, rawRPr: bad })).not.toHaveProperty('rawRPr')
  })

  it('keeps the alternative text of a drawing it has to leave behind', () => {
    const attrs = withMeta({ xml: picture('<a:hlinkClick r:id="rId4"/>') })
    expect(attrs).toMatchObject({ xml: '', altText: 'A logo' })
  })

  it('takes no link from the clipboard', () => {
    for (const meta of [full, { altText: 'x' }])
      expect(withMeta({ ...meta, link: 'file://host/share/x.png' })).not.toHaveProperty('link')
  })

  it('reads nothing from attributes of the element itself', async () => {
    const { editor, pasteAtEnd, close } = await open()
    pasteAtEnd(
      `<img data-inline-image="1" src="${PNG}" style="width:40px;height:20px" xml="&lt;w:r/&gt;" rawrpr="&lt;w:rPr/&gt;" link="x">`,
    )
    const pasted = pictures(editor)[1].node!.attrs
    expect(pasted).toMatchObject({ dataUrl: PNG, widthPx: 40, heightPx: 20, xml: '' })
    expect(pasted.rawRPr).toBeNull()
    expect(pasted.link).toBeNull()
    close()
  })

  it('is no picture without bytes a save can write, and no picture block either', async () => {
    expect(withMeta(full, 'data:image/bmp;base64,AAAA')).toBe(false)
    expect(withMeta(full, 'https://example.com/a.png')).toBe(false)
    expect(pastedRunPictureAttrs(img({ src: PNG }))).toBe(false)
    const { editor, pasteAtEnd, close } = await open()
    pasteAtEnd('<p>one<img data-inline-image="1" src="data:image/bmp;base64,AAAA">two</p>')
    expect(pictures(editor)).toHaveLength(1)
    expect(editor.state.doc.childCount).toBe(2)
    expect(editor.state.doc.lastChild!.textContent).toBe('Targetonetwo')
    close()
  })

  it('goes without its drawing when the payload is too long for the bridge', () => {
    const meta = runPictureClipboardMeta({
      widthPx: 100,
      heightPx: 50,
      xml: 'x'.repeat(MAX_COPY_IMAGE_META_CHARS),
    })
    expect(meta.length).toBeLessThan(200)
    expect(JSON.parse(meta)).toEqual({
      imageWidthPx: 100,
      imageHeightPx: 50,
      runPicture: { widthPx: 100, heightPx: 50 },
    })
  })

  it('fits the bridge with the drawing of an ordinary picture', () => {
    const meta = runPictureClipboardMeta({ widthPx: 100, heightPx: 50, xml: picture() })
    expect(meta.length).toBeLessThanOrEqual(MAX_COPY_IMAGE_META_CHARS)
    expect(copyImageDisplaySize(meta)).toEqual({ width: 100, height: 50 })
  })
})
