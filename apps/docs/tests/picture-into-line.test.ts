/**
 * Word moves an In Line with Text picture like a character: dragged into a
 * line of text it sits between two characters there, and the paragraph it
 * came from stays behind as an empty paragraph with its own properties (the
 * paragraph mark is not part of the picture). Microsoft support, "Wrap text
 * around a picture in Word": the picture "is treated like any text character".
 */
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  buildDocx,
  IMAGE_PARAGRAPH_XML,
} from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions, pictureIntoLine } from '../src/renderer/editor/extensions'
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
    // a new picture: no drawing of its own yet, the save writes one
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
})
