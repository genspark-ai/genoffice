/**
 * Word moves an In Line with Text picture like a character: dragged into a
 * line of text it sits between two characters there, and the paragraph it
 * came from stays behind as an empty paragraph with its own properties (the
 * paragraph mark is not part of the picture). Microsoft support, "Wrap text
 * around a picture in Word": the picture "is treated like any text character".
 */
import { Editor } from '@tiptap/core'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  buildDocx,
  IMAGE_PARAGRAPH_XML,
} from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions, pictureIntoLine } from '../src/renderer/editor/extensions'
import { multiSelectRanges } from '../src/renderer/editor/multi-select'
import { rejectAllRevisions } from '../src/renderer/editor/revisions'
import { inlineDrawingRun } from '../src/renderer/editor/inline-drawing-run'

const CENTERED_PICTURE = IMAGE_PARAGRAPH_XML.replace(
  '<w:p><w:r>',
  '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:noProof/></w:rPr>',
)

describe('inlineDrawingRun', () => {
  it('takes the drawing and its run properties from a picture paragraph', () => {
    const run = inlineDrawingRun(CENTERED_PICTURE)!
    expect(run.xml.startsWith('<w:drawing><wp:inline>')).toBe(true)
    expect(run.xml.endsWith('</w:drawing>')).toBe(true)
    expect(run.rawRPr).toBe('<w:rPr><w:noProof/></w:rPr>')
    expect(inlineDrawingRun(IMAGE_PARAGRAPH_XML)!.rawRPr).toBeNull()
  })

  it('has none for a floating drawing, an alternate-content drawing or two drawings', () => {
    expect(inlineDrawingRun(IMAGE_PARAGRAPH_XML.replace(/wp:inline/g, 'wp:anchor'))).toBeNull()
    expect(
      inlineDrawingRun(
        IMAGE_PARAGRAPH_XML.replace('<w:drawing>', '<mc:AlternateContent><w:drawing>'),
      ),
    ).toBeNull()
    expect(
      inlineDrawingRun(
        IMAGE_PARAGRAPH_XML.replace('</w:r></w:p>', '</w:r>') + IMAGE_PARAGRAPH_XML.slice(5),
      ),
    ).toBeNull()
  })

  it('has none when the paragraph holds more than the picture', () => {
    const withBefore = (xml: string) => IMAGE_PARAGRAPH_XML.replace('<w:p>', '<w:p>' + xml)
    for (const extra of [
      '<w:bookmarkStart w:id="3" w:name="Figure1"/><w:bookmarkEnd w:id="3"/>',
      '<w:commentRangeStart w:id="2"/>',
      '<w:r><w:tab/></w:r>',
      '<w:r><w:t xml:space="preserve">  </w:t></w:r>',
    ])
      expect(inlineDrawingRun(withBefore(extra))).toBeNull()
    expect(
      inlineDrawingRun(
        IMAGE_PARAGRAPH_XML.replace(
          '</w:p>',
          '<w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r></w:p>',
        ),
      ),
    ).toBeNull()
    expect(
      inlineDrawingRun(
        IMAGE_PARAGRAPH_XML.replace('</w:p>', '<w:r><w:rPr><w:b/></w:rPr></w:r></w:p>'),
      ),
    ).not.toBeNull()
  })
})

const LAID_OUT_PICTURE = IMAGE_PARAGRAPH_XML.replace(
  '<w:p>',
  '<w:p><w:pPr><w:keepNext/><w:pageBreakBefore/><w:spacing w:before="240" w:after="120"/>' +
    '<w:ind w:left="720"/><w:jc w:val="center"/></w:pPr>',
)

describe('the paragraph a picture was dragged out of', () => {
  const dragOut = async () => {
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:p><w:r><w:t xml:space="preserve">Hello world</w:t></w:r></w:p>' + LAID_OUT_PICTURE,
        withImage: true,
      }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const picturePos = editor.state.doc.child(0).nodeSize
    editor.view.dispatch(
      pictureIntoLine(editor.view, picturePos, editor.state.doc.nodeAt(picturePos)!, 1 + 6),
    )
    const leftPos = editor.state.doc.child(0).nodeSize
    const savedLeft = async () => {
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const saved = await saveDocx(parsed, plan.saveBlocks)
      const xml = (
        await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
      ).replace(/^[\s\S]*<w:body>/, '')
      return xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g)![1]
    }
    return { editor, leftPos, savedLeft }
  }

  it('shows the indent and spacing of the picture paragraph', async () => {
    const { editor, leftPos } = await dragOut()
    expect(editor.state.doc.nodeAt(leftPos)!.attrs).toMatchObject({
      align: 'center',
      indentLeft: 720,
      spaceBefore: 240,
      spaceAfter: 120,
      pageBreakBefore: true,
    })
    editor.destroy()
  })

  it('saves its paragraph properties with text typed into it', async () => {
    const { editor, leftPos, savedLeft } = await dragOut()
    editor.view.dispatch(editor.state.tr.insertText('Caption', leftPos + 1))
    const left = await savedLeft()
    expect(left).toContain('Caption')
    expect(left).toContain(
      '<w:pPr><w:keepNext/><w:pageBreakBefore/><w:spacing w:before="240" w:after="120"/>' +
        '<w:ind w:left="720"/><w:jc w:val="center"/></w:pPr>',
    )
    editor.destroy()
  })

  it('saves a reformat made since on top of them', async () => {
    const { editor, leftPos, savedLeft } = await dragOut()
    const tr = editor.state.tr.insertText('Caption', leftPos + 1)
    tr.setNodeAttribute(leftPos, 'align', 'right')
    editor.view.dispatch(tr)
    const left = await savedLeft()
    expect(left).toContain('<w:jc w:val="right"/>')
    expect(left).not.toContain('<w:jc w:val="center"/>')
    for (const kept of [
      '<w:keepNext/>',
      '<w:pageBreakBefore/>',
      '<w:spacing w:before="240" w:after="120"/>',
      '<w:ind w:left="720"/>',
    ])
      expect(left).toContain(kept)
    editor.destroy()
  })
})

describe('a picture paragraph dropped into a line of text', () => {
  it('becomes a picture run there and leaves its paragraph behind, in the editor and the saved file', async () => {
    const source = await buildDocx({
      bodyXml:
        '<w:p><w:r><w:t xml:space="preserve">Hello world</w:t></w:r></w:p>' +
        CENTERED_PICTURE +
        '<w:p><w:r><w:t>B</w:t></w:r></w:p>',
      withImage: true,
    })
    const parsed = await parseDocx(source)
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    let picturePos = -1
    editor.state.doc.forEach((node, pos) => {
      if (node.type.name === 'docProtected') picturePos = pos
    })
    const picture = editor.state.doc.nodeAt(picturePos)!
    expect(picture.attrs.imageDrawingRun).not.toBeNull()
    // between "Hello " and "world"
    editor.view.dispatch(pictureIntoLine(editor.view, picturePos, picture, 1 + 6))

    const first = editor.state.doc.child(0)
    expect(first.childCount).toBe(3)
    expect(first.child(0).text).toBe('Hello ')
    expect(first.child(1).type.name).toBe('docInlineImage')
    expect(first.child(2).text).toBe('world')
    const left = editor.state.doc.child(1)
    expect(left.type.name).toBe('docParagraph')
    expect(left.content.size).toBe(0)
    expect(editor.state.doc.child(2).textContent).toBe('B')

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const saved = await saveDocx(parsed, plan.saveBlocks)
    const xml = (
      await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
    ).replace(/^[\s\S]*<w:body>/, '')
    const paragraphs = xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g)!
    expect(paragraphs[0]).toMatch(/Hello [\s\S]*<w:drawing>[\s\S]*r:embed="rId10"[\s\S]*world/)
    expect(paragraphs[0]).toContain('<w:noProof/>')
    // the paragraph mark stays, centered as it was, without the picture
    expect(paragraphs[1]).not.toContain('<w:drawing')
    expect(paragraphs[1]).toContain('<w:jc w:val="center"/>')
    expect(xml.match(/<w:drawing>/g)!.length).toBe(1)

    // and it reopens as a picture in the line
    const reopened = await parseDocx(saved)
    const runs = reopened.blocks[0].runs ?? []
    expect(runs.map((r) => (r.image ? 'IMG' : r.text)).join('|')).toBe('Hello |IMG|world')
    editor.destroy()
  })
})

describe('a copy of a dragged picture (Option-drag on a Mac, Ctrl-drag elsewhere)', () => {
  it('lands in the line as a picture of its own and leaves the original', async () => {
    const source = await buildDocx({
      bodyXml:
        '<w:p><w:r><w:t xml:space="preserve">Hello world</w:t></w:r></w:p>' + CENTERED_PICTURE,
      withImage: true,
    })
    const parsed = await parseDocx(source)
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    let picturePos = -1
    editor.state.doc.forEach((node, pos) => {
      if (node.type.name === 'docProtected') picturePos = pos
    })
    const wrapper = editor.view.nodeDOM(picturePos) as HTMLElement
    const imageBox = wrapper.querySelector<HTMLElement>('.doc-img-wrap')!
    imageBox.getBoundingClientRect = () => new DOMRect(200, 100, 100, 100)
    editor.view.posAtCoords = () => ({ pos: 1 + 6, inside: -1 })
    editor.view.coordsAtPos = () => ({ left: 160, right: 160, top: 40, bottom: 56 })
    const mac = /mac/i.test(navigator.platform)
    imageBox.dispatchEvent(
      new MouseEvent('mousedown', { bubbles: true, button: 0, clientX: 250, clientY: 150 }),
    )
    window.dispatchEvent(
      new MouseEvent('mousemove', { clientX: 160, clientY: 48, altKey: mac, ctrlKey: !mac }),
    )
    expect(document.body.classList.contains('docs-inline-pic-copy')).toBe(true)
    window.dispatchEvent(
      new MouseEvent('mouseup', { clientX: 160, clientY: 48, altKey: mac, ctrlKey: !mac }),
    )
    expect(document.body.classList.contains('docs-inline-pic-copy')).toBe(false)
    // the bytes are read before the copy lands
    await new Promise((resolve) => setTimeout(resolve, 0))
    const line = editor.state.doc.child(0)
    expect(line.content.content.map((n) => n.text ?? n.type.name)).toEqual([
      'Hello ',
      'docInlineImage',
      'world',
    ])
    // a picture without a drawing id to tell apart: the save draws a plain one
    expect(line.child(1).attrs.xml).toBe('')
    expect(editor.state.doc.child(1).type.name).toBe('docProtected')

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const saved = await saveDocx(parsed, plan.saveBlocks)
    const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
    expect(xml.match(/<w:drawing>/g)!.length).toBe(2)
    const ids = [...xml.matchAll(/<wp:docPr id="(\d+)"/g)].map((m) => m[1])
    expect(new Set(ids).size).toBe(ids.length)
    editor.destroy()
  })

  it('is the same picture: its drawing with the alternative text and effects, and its outline', async () => {
    const described = CENTERED_PICTURE.replace(
      '<a:graphic ',
      '<wp:docPr id="7" name="Picture 7" descr="A chart"/><a:graphic ',
    ).replace(
      '<a:blip r:embed="rId10"/>',
      '<a:blip r:embed="rId10"><a:lum bright="40000"/></a:blip>',
    )
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml: '<w:p><w:r><w:t xml:space="preserve">Hello world</w:t></w:r></w:p>' + described,
        withImage: true,
      }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const picturePos = editor.state.doc.child(0).nodeSize
    const border = { color: '#ff0000', widthPt: 1 }
    editor.view.dispatch(editor.state.tr.setNodeAttribute(picturePos, 'imageBorder', border))
    const wrapper = editor.view.nodeDOM(picturePos) as HTMLElement
    const imageBox = wrapper.querySelector<HTMLElement>('.doc-img-wrap')!
    imageBox.getBoundingClientRect = () => new DOMRect(200, 100, 100, 100)
    editor.view.posAtCoords = () => ({ pos: 1 + 6, inside: -1 })
    editor.view.coordsAtPos = () => ({ left: 160, right: 160, top: 40, bottom: 56 })
    const mac = /mac/i.test(navigator.platform)
    const keys = { altKey: mac, ctrlKey: !mac }
    imageBox.dispatchEvent(
      new MouseEvent('mousedown', { bubbles: true, button: 0, clientX: 250, clientY: 150 }),
    )
    window.dispatchEvent(new MouseEvent('mousemove', { clientX: 160, clientY: 48, ...keys }))
    window.dispatchEvent(new MouseEvent('mouseup', { clientX: 160, clientY: 48, ...keys }))
    await new Promise((resolve) => setTimeout(resolve, 0))
    const copy = editor.state.doc.child(0).child(1)
    expect(copy.type.name).toBe('docInlineImage')
    expect(copy.attrs.border).toEqual(border)
    expect(copy.attrs.rawRPr).toBe('<w:rPr><w:noProof/></w:rPr>')
    expect(copy.attrs.xml).toContain('descr="A chart"')
    expect(copy.attrs.xml).toContain('<a:lum bright="40000"/>')
    expect(copy.attrs.xml).not.toContain('rId10')

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const saved = await saveDocx(parsed, plan.saveBlocks, {
      newPictures: plan.newPictures,
    } as never)
    const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
    expect(xml.match(/descr="A chart"/g)!.length).toBe(2)
    expect(xml.match(/<a:lum bright="40000"\/>/g)!.length).toBe(2)
    expect(xml).not.toContain('aidocs-new-pic-')
    const ids = [...xml.matchAll(/<wp:docPr id="(\d+)"/g)].map((m) => m[1])
    expect(ids.length).toBe(2)
    expect(new Set(ids).size).toBe(2)
    editor.destroy()
  })
})

const HELLO = '<w:p><w:r><w:t xml:space="preserve">Hello world</w:t></w:r></w:p>'
const PICTURE_RUN = IMAGE_PARAGRAPH_XML.replace(/^<w:p>/, '').replace(/<\/w:p>$/, '')

async function open(bodyXml: string) {
  const parsed = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  // jsdom has no hit testing
  ;(document as { caretRangeFromPoint?: unknown }).caretRangeFromPoint ??= () => null
  ;(document as { elementsFromPoint?: unknown }).elementsFromPoint ??= () => []
  return editor
}

const names = (editor: Editor): string[] => {
  const out: string[] = []
  editor.state.doc.descendants((node) => {
    if (!node.isText && node.type.name !== 'docParagraph') out.push(node.type.name)
  })
  return out
}

/** press the picture block and let it go over "Hello |world", the lower half of that paragraph */
function dragBlockIntoHello(editor: Editor): void {
  let picturePos = -1
  editor.state.doc.forEach((node, pos) => {
    if (node.type.name === 'docProtected') picturePos = pos
  })
  const wrapper = editor.view.nodeDOM(picturePos) as HTMLElement
  ;(editor.view.nodeDOM(0) as HTMLElement).getBoundingClientRect = () =>
    new DOMRect(100, 40, 500, 20)
  const imageBox = wrapper.querySelector<HTMLElement>('.doc-img-wrap')!
  imageBox.getBoundingClientRect = () => new DOMRect(200, 100, 100, 100)
  editor.view.posAtCoords = () => ({ pos: 1 + 6, inside: -1 })
  editor.view.coordsAtPos = () => ({ left: 160, right: 160, top: 40, bottom: 56 })
  imageBox.dispatchEvent(
    new MouseEvent('mousedown', { bubbles: true, button: 0, clientX: 250, clientY: 150 }),
  )
  window.dispatchEvent(new MouseEvent('mousemove', { clientX: 160, clientY: 42 }))
  window.dispatchEvent(new MouseEvent('mouseup', { clientX: 160, clientY: 42 }))
}

describe('a picture block that stays a block when dragged over a line of text', () => {
  it('moves whole while changes are tracked, so rejecting the move puts the picture back', async () => {
    const editor = await open(HELLO + '<w:p><w:r><w:t>B</w:t></w:r></w:p>' + CENTERED_PICTURE)
    const storage = editor.storage.trackChanges as { enabled: boolean; author: string }
    storage.enabled = true
    storage.author = 'Reviewer'
    dragBlockIntoHello(editor)
    expect(names(editor)).not.toContain('docInlineImage')
    expect(editor.state.doc.child(1).attrs.blockRevision?.kind).toBe('ins')
    rejectAllRevisions(editor)
    expect(
      editor.state.doc.content.content.map((node) => node.textContent || node.type.name),
    ).toEqual(['Hello world', 'B', 'docProtected'])
    editor.destroy()
  })

  it('moves whole with alternative text or a link changed since the file was read', async () => {
    for (const edit of [{ imageAlt: 'A chart' }, { imageLink: 'file:///other.png' }]) {
      const editor = await open(HELLO + '<w:p><w:r><w:t>B</w:t></w:r></w:p>' + CENTERED_PICTURE)
      const pos = editor.state.doc.content.size - editor.state.doc.lastChild!.nodeSize
      editor.view.dispatch(
        editor.state.tr.setNodeMarkup(pos, undefined, {
          ...editor.state.doc.lastChild!.attrs,
          ...edit,
        }),
      )
      dragBlockIntoHello(editor)
      expect(names(editor)).toEqual(['docProtected'])
      expect(editor.state.doc.child(0).attrs).toMatchObject(edit)
      editor.destroy()
    }
  })

  it('goes into the line untouched, its outline with it', async () => {
    const editor = await open(HELLO + '<w:p><w:r><w:t>B</w:t></w:r></w:p>' + CENTERED_PICTURE)
    const pos = editor.state.doc.content.size - editor.state.doc.lastChild!.nodeSize
    const border = { color: '#ff0000', widthPt: 1 }
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(pos, undefined, {
        ...editor.state.doc.lastChild!.attrs,
        imageBorder: border,
      }),
    )
    dragBlockIntoHello(editor)
    expect(editor.state.doc.child(0).child(1).type.name).toBe('docInlineImage')
    expect(editor.state.doc.child(0).child(1).attrs.border).toEqual(border)
    editor.destroy()
  })
})

describe('a picture in a line of text', () => {
  const press = (editor: Editor, init: MouseEventInit = {}) => {
    let pos = -1
    editor.state.doc.descendants((node, p) => {
      if (node.type.name === 'docInlineImage') pos = p
    })
    const img = (editor.view.nodeDOM(pos) as HTMLElement).querySelector('img')!
    img.getBoundingClientRect = () => new DOMRect(100, 100, 50, 50)
    img.dispatchEvent(
      new MouseEvent('mousedown', {
        bubbles: true,
        cancelable: true,
        button: 0,
        clientX: 120,
        clientY: 120,
        ...init,
      }),
    )
    return { pos, img }
  }

  it('does not move while it is a tracked insertion or deletion', async () => {
    for (const tag of ['ins', 'del']) {
      const editor = await open(
        '<w:p><w:r><w:t xml:space="preserve">Hello </w:t></w:r>' +
          `<w:${tag} w:id="7" w:author="Reviewer" w:date="2026-01-01T00:00:00Z">${PICTURE_RUN}</w:${tag}>` +
          '<w:r><w:t xml:space="preserve">big world</w:t></w:r></w:p>',
      )
      const { pos } = press(editor)
      expect(editor.state.doc.nodeAt(pos)!.marks.map((m) => m.type.name)).toContain(tag)
      editor.view.posAtCoords = () => ({ pos: pos + 1 + 4, inside: -1 })
      editor.view.coordsAtPos = () => ({ left: 300, right: 300, top: 100, bottom: 116 })
      window.dispatchEvent(new MouseEvent('mousemove', { clientX: 300, clientY: 108 }))
      window.dispatchEvent(new MouseEvent('mouseup', { clientX: 300, clientY: 108 }))
      expect(editor.state.doc.nodeAt(pos)?.type.name).toBe('docInlineImage')
      editor.destroy()
    }
  })

  it('still adds to the selection on a Cmd/Ctrl-click', async () => {
    const editor = await open(
      '<w:p><w:r><w:t xml:space="preserve">Hello </w:t></w:r>' +
        PICTURE_RUN +
        '<w:r><w:t xml:space="preserve">big world</w:t></w:r></w:p>',
    )
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 1, 6)))
    const init = { ctrlKey: true, metaKey: true }
    // the click lands in "world"
    editor.view.posAtCoords = () => ({ pos: 14, inside: 0 })
    press(editor, init)
    expect(editor.state.selection instanceof NodeSelection).toBe(false)
    window.dispatchEvent(
      new MouseEvent('mouseup', { button: 0, clientX: 120, clientY: 120, ...init }),
    )
    expect(multiSelectRanges(editor.view)).toEqual([
      { from: 1, to: 6 },
      { from: 12, to: 17 },
    ])
    expect(document.body.classList.contains('docs-inline-pic-moving')).toBe(false)
    editor.destroy()
  })
})
