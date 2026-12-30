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
import { editorExtensions } from '../src/renderer/editor/extensions'
import { setFloatingWrap } from '../src/renderer/editor/floating-z-order'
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

  it('takes a floating drawing too: set In Line with Text it is that run', () => {
    const run = inlineDrawingRun(IMAGE_PARAGRAPH_XML.replace(/wp:inline/g, 'wp:anchor'))!
    expect(run.xml.startsWith('<w:drawing><wp:anchor>')).toBe(true)
  })

  it('has none for an alternate-content drawing or two drawings', () => {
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
  return { editor, parsed }
}

const names = (editor: Editor): string[] => {
  const out: string[] = []
  editor.state.doc.descendants((node) => {
    if (!node.isText && node.type.name !== 'docParagraph') out.push(node.type.name)
  })
  return out
}

const picturePosOf = (editor: Editor): number => {
  let pos = -1
  editor.state.doc.descendants((node, p) => {
    if (pos === -1 && node.type.name === 'docInlineImage') pos = p
  })
  return pos
}

/** between "Hello " and "world" of a first paragraph */
const IN_HELLO = 1 + 6

/** press the picture of a line and let it go at the text position `into` */
function dragPictureInto(editor: Editor, into: number, keys: MouseEventInit = {}): void {
  const img = (editor.view.nodeDOM(picturePosOf(editor)) as HTMLElement).querySelector('img')!
  img.getBoundingClientRect = () => new DOMRect(200, 100, 100, 100)
  editor.view.posAtCoords = () => ({ pos: into, inside: -1 })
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
  window.dispatchEvent(new MouseEvent('mousemove', { clientX: 160, clientY: 48, ...keys }))
  window.dispatchEvent(new MouseEvent('mouseup', { clientX: 160, clientY: 48, ...keys }))
}

async function bodyParagraphs(editor: Editor, parsed: Awaited<ReturnType<typeof parseDocx>>) {
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  const saved = await saveDocx(parsed, plan.saveBlocks, { newPictures: plan.newPictures })
  const xml = (
    await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
  ).replace(/^[\s\S]*<w:body>/, '')
  return { saved, xml, paragraphs: xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g)! }
}

describe('the paragraph a picture was dragged out of', () => {
  const dragOut = async () => {
    const { editor, parsed } = await open(HELLO + LAID_OUT_PICTURE)
    expect(names(editor)).toEqual(['docInlineImage'])
    dragPictureInto(editor, IN_HELLO)
    expect(editor.state.doc.child(0).child(1).type.name).toBe('docInlineImage')
    const leftPos = editor.state.doc.child(0).nodeSize
    expect(editor.state.doc.nodeAt(leftPos)!.content.size).toBe(0)
    const savedLeft = async () => (await bodyParagraphs(editor, parsed)).paragraphs[1]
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

describe('a picture alone in its paragraph dropped into a line of text', () => {
  it('moves there as the picture run it is and leaves its paragraph behind, in the editor and the saved file', async () => {
    const { editor, parsed } = await open(
      HELLO + CENTERED_PICTURE + '<w:p><w:r><w:t>B</w:t></w:r></w:p>',
    )
    const picture = editor.state.doc.nodeAt(picturePosOf(editor))!
    expect(editor.state.doc.child(1).childCount).toBe(1)
    dragPictureInto(editor, IN_HELLO)

    const first = editor.state.doc.child(0)
    expect(first.childCount).toBe(3)
    expect(first.child(0).text).toBe('Hello ')
    expect(first.child(1).eq(picture)).toBe(true)
    expect(first.child(2).text).toBe('world')
    // still the selected object
    const { selection } = editor.state
    expect(selection instanceof NodeSelection && selection.from).toBe(IN_HELLO)
    const left = editor.state.doc.child(1)
    expect(left.type.name).toBe('docParagraph')
    expect(left.content.size).toBe(0)
    expect(left.attrs.align).toBe('center')
    expect(editor.state.doc.child(2).textContent).toBe('B')

    const { saved, xml, paragraphs } = await bodyParagraphs(editor, parsed)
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

    // one undo step puts it back alone in its paragraph
    editor.commands.undo()
    expect(editor.state.doc.child(0).textContent).toBe('Hello world')
    expect(editor.state.doc.child(1).firstChild?.eq(picture)).toBe(true)
    editor.destroy()
  })

  it('moves with alternative text or a link changed since the file was read', async () => {
    for (const edit of [{ altText: 'A chart' }, { link: 'file:///other.png' }]) {
      const { editor } = await open(HELLO + '<w:p><w:r><w:t>B</w:t></w:r></w:p>' + CENTERED_PICTURE)
      const pos = picturePosOf(editor)
      editor.view.dispatch(
        editor.state.tr.setNodeMarkup(pos, undefined, {
          ...editor.state.doc.nodeAt(pos)!.attrs,
          ...edit,
        }),
      )
      dragPictureInto(editor, IN_HELLO)
      expect(names(editor)).toEqual(['docInlineImage'])
      expect(editor.state.doc.child(0).child(1).attrs).toMatchObject(edit)
      expect(editor.state.doc.child(2).content.size).toBe(0)
      editor.destroy()
    }
  })

  it('goes into the line untouched, its outline with it', async () => {
    const { editor } = await open(HELLO + '<w:p><w:r><w:t>B</w:t></w:r></w:p>' + CENTERED_PICTURE)
    const pos = picturePosOf(editor)
    const border = { color: '#ff0000', widthPt: 1 }
    editor.view.dispatch(editor.state.tr.setNodeAttribute(pos, 'border', border))
    const outlined = editor.state.doc.nodeAt(pos)!
    dragPictureInto(editor, IN_HELLO)
    expect(editor.state.doc.child(0).child(1).eq(outlined)).toBe(true)
    expect(editor.state.doc.child(0).child(1).attrs.border).toEqual(border)
    editor.destroy()
  })

  it('is a recorded move while changes are tracked, so rejecting it puts the picture back', async () => {
    const { editor } = await open(HELLO + '<w:p><w:r><w:t>B</w:t></w:r></w:p>' + CENTERED_PICTURE)
    const storage = editor.storage.trackChanges as { enabled: boolean; author: string }
    storage.enabled = true
    storage.author = 'Reviewer'
    dragPictureInto(editor, IN_HELLO)
    const marksOf = (node: { marks: readonly { type: { name: string } }[] } | null | undefined) =>
      (node?.marks ?? []).map((m) => m.type.name)
    const landed = editor.state.doc.child(0).child(1)
    expect(landed.type.name).toBe('docInlineImage')
    expect(marksOf(landed)).toContain('ins')
    const left = editor.state.doc.child(2).firstChild
    expect(left?.type.name).toBe('docInlineImage')
    expect(marksOf(left)).toContain('del')
    rejectAllRevisions(editor)
    expect(
      editor.state.doc.content.content.map(
        (node) => node.textContent || node.firstChild?.type.name || node.type.name,
      ),
    ).toEqual(['Hello world', 'B', 'docInlineImage'])
    expect(marksOf(editor.state.doc.child(2).firstChild)).not.toContain('del')
    editor.destroy()
  })
})

const mac = /mac/i.test(navigator.platform)
const COPY_KEYS = { altKey: mac, ctrlKey: !mac }

describe('a copy of a dragged picture (Option-drag on a Mac, Ctrl-drag elsewhere)', () => {
  it('lands in the line as a picture of its own and leaves the original', async () => {
    const { editor, parsed } = await open(HELLO + CENTERED_PICTURE)
    const original = editor.state.doc.nodeAt(picturePosOf(editor))!
    const img = (editor.view.nodeDOM(picturePosOf(editor)) as HTMLElement).querySelector('img')!
    img.getBoundingClientRect = () => new DOMRect(200, 100, 100, 100)
    editor.view.posAtCoords = () => ({ pos: IN_HELLO, inside: -1 })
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
    window.dispatchEvent(new MouseEvent('mousemove', { clientX: 160, clientY: 48, ...COPY_KEYS }))
    expect(document.body.classList.contains('docs-inline-pic-copy')).toBe(true)
    window.dispatchEvent(new MouseEvent('mouseup', { clientX: 160, clientY: 48, ...COPY_KEYS }))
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
    expect(editor.state.doc.child(1).firstChild?.eq(original)).toBe(true)

    const { xml } = await bodyParagraphs(editor, parsed)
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
    const { editor, parsed } = await open(HELLO + described)
    const border = { color: '#ff0000', widthPt: 1 }
    editor.view.dispatch(editor.state.tr.setNodeAttribute(picturePosOf(editor), 'border', border))
    dragPictureInto(editor, IN_HELLO, COPY_KEYS)
    await new Promise((resolve) => setTimeout(resolve, 0))
    const copy = editor.state.doc.child(0).child(1)
    expect(copy.type.name).toBe('docInlineImage')
    expect(copy.attrs.border).toEqual(border)
    expect(copy.attrs.rawRPr).toBe('<w:rPr><w:noProof/></w:rPr>')
    expect(copy.attrs.xml).toContain('descr="A chart"')
    expect(copy.attrs.xml).toContain('<a:lum bright="40000"/>')
    expect(copy.attrs.xml).not.toContain('rId10')
    expect(editor.state.doc.child(1).firstChild?.type.name).toBe('docInlineImage')

    const { xml } = await bodyParagraphs(editor, parsed)
    expect(xml.match(/descr="A chart"/g)!.length).toBe(2)
    expect(xml.match(/<a:lum bright="40000"\/>/g)!.length).toBe(2)
    expect(xml).not.toContain('aidocs-new-pic-')
    const ids = [...xml.matchAll(/<wp:docPr id="(\d+)"/g)].map((m) => m[1])
    expect(ids.length).toBe(2)
    expect(new Set(ids).size).toBe(2)
    editor.destroy()
  })
})

/** a cropped picture text wraps around: taken In Line with Text it stays a picture block */
const CROPPED_FLOATING = IMAGE_PARAGRAPH_XML.replace(
  /<wp:inline>([\s\S]*?)<\/wp:inline>/,
  (_m, inner: string) =>
    '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/>' +
    '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
    inner
      .replace(/(<wp:extent[^>]*\/>)/, '$1<wp:wrapSquare wrapText="bothSides"/>')
      .replace('<a:blip r:embed="rId10"/>', '<a:blip r:embed="rId10"/><a:srcRect l="10000"/>') +
    '</wp:anchor>',
)

describe('a picture block that cannot sit in a line, dragged over a line of text', () => {
  it('moves whole to the block boundary under the pointer', async () => {
    const { editor } = await open(HELLO + '<w:p><w:r><w:t>B</w:t></w:r></w:p>' + CROPPED_FLOATING)
    const pos = editor.state.doc.content.size - editor.state.doc.lastChild!.nodeSize
    expect(editor.state.doc.lastChild!.attrs.imageCrop).toBeTruthy()
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
    setFloatingWrap(editor, null)
    const block = editor.state.doc.lastChild!
    expect(block.type.name).toBe('docProtected')
    expect(block.attrs.imageWrap).toBeNull()

    const wrapper = editor.view.nodeDOM(pos) as HTMLElement
    ;(editor.view.nodeDOM(0) as HTMLElement).getBoundingClientRect = () =>
      new DOMRect(100, 40, 500, 20)
    const imageBox = wrapper.querySelector<HTMLElement>('.doc-img-wrap')!
    imageBox.getBoundingClientRect = () => new DOMRect(200, 100, 100, 100)
    editor.view.posAtCoords = () => ({ pos: IN_HELLO, inside: -1 })
    editor.view.coordsAtPos = () => ({ left: 160, right: 160, top: 40, bottom: 56 })
    imageBox.dispatchEvent(
      new MouseEvent('mousedown', { bubbles: true, button: 0, clientX: 250, clientY: 150 }),
    )
    // the upper half of the first paragraph
    window.dispatchEvent(new MouseEvent('mousemove', { clientX: 160, clientY: 42 }))
    window.dispatchEvent(new MouseEvent('mouseup', { clientX: 160, clientY: 42 }))
    expect(names(editor)).toEqual(['docProtected'])
    expect(editor.state.doc.child(0).eq(block)).toBe(true)
    expect(editor.state.doc.child(1).textContent).toBe('Hello world')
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
      const { editor } = await open(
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
    const { editor } = await open(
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
