/**
 * A picture that is new goes in no wider than the text column it lands in
 * (Word fits it as it inserts it): the column is measured from the caret's
 * block, a table cell is its own column, and pictures in HTML pasted from
 * another program are fitted the same way.
 */
import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { Selection } from '@tiptap/pm/state'
import { buildBlankDocx, parseDocx } from '@genoffice/docx-engine'
import {
  fitPastedPictures,
  insertPictureAtSelection,
  pictureFitWidthPx,
} from '../src/renderer/editor/insert-picture'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

const TINY_PNG_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='

const picture = (widthPx: number, heightPx: number) => ({
  dataUrl: `data:image/png;base64,${TINY_PNG_BASE64}`,
  base64: TINY_PNG_BASE64,
  mime: 'image/png',
  widthPx,
  heightPx,
  label: 'Picture',
})

let editor: Editor

async function openBlank() {
  const parsed = await parseDocx(await buildBlankDocx())
  editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  return editor
}

afterEach(() => editor?.destroy())

/** jsdom lays nothing out: give the caret's paragraph the box a column would */
function layOut(ed: Editor, width: number) {
  const block = ed.view.nodeDOM(ed.state.selection.$from.before(1)) as HTMLElement
  Object.defineProperty(block, 'offsetWidth', { value: width, configurable: true })
}

function layOutAt(ed: Editor, pos: number, width: number) {
  Object.defineProperty(ed.view.nodeDOM(pos), 'offsetWidth', { value: width, configurable: true })
}

function insertedSize(ed: Editor): [number, number] {
  let size: [number, number] | null = null
  ed.state.doc.descendants((node) => {
    if (!size && node.type.name === 'docInlineImage')
      size = [node.attrs.widthPx, node.attrs.heightPx]
    return !size
  })
  if (!size) throw new Error('no picture')
  return size
}

describe('the column a new picture is fitted to', () => {
  it('is the box of the block the caret is in', async () => {
    const ed = await openBlank()
    expect(pictureFitWidthPx(ed.view)).toBe(0)
    layOut(ed, 602)
    expect(pictureFitWidthPx(ed.view)).toBe(602)
  })

  it('is the column of a selected block, which the picture replaces', async () => {
    const ed = await openBlank()
    ed.commands.insertContentAt(0, {
      type: 'docProtected',
      attrs: {
        blockType: 'image',
        imageDataUrl: `data:image/png;base64,${TINY_PNG_BASE64}`,
        imageWidthPx: 100,
        imageHeightPx: 50,
        imageWrap: 'square',
      },
    })
    let at = -1
    ed.state.doc.forEach((node, pos) => {
      if (node.type.name === 'docProtected') at = pos
    })
    ed.commands.setNodeSelection(at)
    expect(ed.state.selection.$from.depth).toBe(0)
    layOutAt(ed, at, 277)
    expect(pictureFitWidthPx(ed.view)).toBe(277)
  })

  it('is the column of the last block of a selection: the section of its end stays', async () => {
    const ed = await openBlank()
    ed.commands.insertContent([{ type: 'docParagraph' }, { type: 'docParagraph' }])
    layOutAt(ed, 0, 602)
    let last = 0
    ed.state.doc.forEach((_node, pos) => (last = pos))
    expect(last).toBeGreaterThan(0)
    layOutAt(ed, last, 277)
    ed.commands.selectAll()
    expect(pictureFitWidthPx(ed.view)).toBe(277)
    ed.commands.setTextSelection({ from: 1, to: ed.state.doc.content.size - 1 })
    expect(pictureFitWidthPx(ed.view)).toBe(277)
  })

  it('is the block before a gap at the end, and never a section break strip', async () => {
    const ed = await openBlank()
    const { doc } = ed.state
    layOutAt(ed, 0, 410)
    ed.view.dispatch(
      ed.state.tr.setSelection(
        Selection.fromJSON(doc, { type: 'gapcursor', pos: doc.content.size }),
      ),
    )
    expect(pictureFitWidthPx(ed.view)).toBe(410)
    ;(ed.view.nodeDOM(0) as HTMLElement).dataset.sectBreak = '1'
    Object.defineProperty(ed.view.dom, 'clientWidth', { value: 602, configurable: true })
    expect(pictureFitWidthPx(ed.view)).toBe(602)
  })

  it('falls back to the page box when no block is laid out', async () => {
    const ed = await openBlank()
    ed.commands.selectAll()
    Object.defineProperty(ed.view.dom, 'clientWidth', { value: 410, configurable: true })
    expect(pictureFitWidthPx(ed.view)).toBe(410)
  })
})

describe('a picture inserted at the caret', () => {
  it('is scaled down to the column, sides in proportion', async () => {
    const ed = await openBlank()
    layOut(ed, 602)
    insertPictureAtSelection(ed, picture(1300, 220))
    expect(insertedSize(ed)).toEqual([602, 102])
  })

  it('keeps its size when it fits', async () => {
    const ed = await openBlank()
    layOut(ed, 602)
    insertPictureAtSelection(ed, picture(300, 150))
    expect(insertedSize(ed)).toEqual([300, 150])
  })

  it('takes a US Letter column while the page is not laid out', async () => {
    const ed = await openBlank()
    insertPictureAtSelection(ed, picture(1248, 100))
    expect(insertedSize(ed)).toEqual([624, 50])
  })
})

describe('pictures pasted from another program', () => {
  it('are fitted when in line, and left alone when floating, in a table or unmeasured', async () => {
    const ed = await openBlank()
    const { schema } = ed.state
    const block = (imageWidthPx: number, imageWrap: string | null = null) =>
      schema.nodes.docProtected.create({
        blockType: 'image',
        imageDataUrl: `data:image/png;base64,${TINY_PNG_BASE64}`,
        imageWidthPx,
        imageHeightPx: imageWidthPx / 2,
        imageWrap,
      })
    const content = schema.nodes.doc.create(null, [
      block(1204),
      block(300),
      block(1204, 'square-left'),
    ]).content
    const sizes = (fragment: typeof content) =>
      [0, 1, 2].map((i) => [
        fragment.child(i).attrs.imageWidthPx,
        fragment.child(i).attrs.imageHeightPx,
      ])
    expect(sizes(fitPastedPictures(content, 602))).toEqual([
      [602, 301],
      [300, 150],
      [1204, 602],
    ])
    expect(sizes(fitPastedPictures(content, 0))).toEqual(sizes(content))
  })

  it('take the side their markup leaves out from their own pixels, then fit', async () => {
    const ed = await openBlank()
    const { schema } = ed.state
    // a PNG header that states 1300 x 130
    const header = [137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82]
    const png = Buffer.from([...header, 0, 0, 5, 20, 0, 0, 0, 130, 8, 6, 0, 0, 0]).toString(
      'base64',
    )
    const sized = (
      imageWidthPx: number | null,
      imageHeightPx: number | null,
      maxWidth: number,
      base64 = png,
    ) => {
      const node = schema.nodes.docProtected.create({
        blockType: 'image',
        imageDataUrl: `data:image/png;base64,${base64}`,
        imageWidthPx,
        imageHeightPx,
      })
      const { attrs } = fitPastedPictures(
        schema.nodes.doc.create(null, [node]).content,
        maxWidth,
      ).child(0)
      return [attrs.imageWidthPx, attrs.imageHeightPx]
    }
    expect(sized(1300, null, 602)).toEqual([602, 60])
    expect(sized(null, 65, 602)).toEqual([602, 60])
    expect(sized(null, null, 602)).toEqual([602, 60])
    expect(sized(400, null, 602)).toEqual([400, 40])
    // the page is not laid out: the picture still gets both its sides
    expect(sized(null, null, 0)).toEqual([1300, 130])
    // bytes that state no size: left as the markup has it
    expect(sized(1300, null, 602, 'AAAA')).toEqual([1300, null])
  })
})
