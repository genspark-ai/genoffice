/**
 * Insert > Picture and a pasted bitmap put the picture into the text at the
 * caret, as a character of the caret's paragraph: the paragraph is not split
 * and keeps its formatting. (Several pictures in one step and the save are in
 * icon-library.test.ts and cell-picture-insert.test.ts.)
 */
import { Editor } from '@tiptap/core'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import { CellSelection } from '@tiptap/pm/tables'
import { afterEach, describe, expect, it } from 'vitest'
import { insertTableAt } from '../src/renderer/components/ribbon-tabs'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  insertPictureAtSelection,
  insertPicturesInLine,
} from '../src/renderer/editor/insert-picture'

const TINY_PNG_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
const PIXEL = `data:image/png;base64,${TINY_PNG_BASE64}`

const picture = (widthPx = 120) => ({
  dataUrl: PIXEL,
  base64: TINY_PNG_BASE64,
  mime: 'image/png',
  widthPx,
  heightPx: 80,
  label: 'Picture',
})

const para = (text = '', attrs: Record<string, unknown> = {}) => ({
  type: 'docParagraph',
  attrs,
  content: text ? [{ type: 'text', text }] : [],
})
const floating = {
  type: 'docProtected',
  attrs: {
    blockType: 'image',
    imageDataUrl: PIXEL,
    imageWidthPx: 60,
    imageHeightPx: 40,
    imageWrap: 'square-left',
    imageOffsetXEmu: 0,
    imageOffsetYEmu: 0,
  },
}

let editor: Editor | null = null
afterEach(() => {
  editor?.destroy()
  editor = null
})

function open(content: Array<Record<string, unknown>>): Editor {
  editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: { type: 'doc', content } as never,
  })
  return editor
}

/** each block as its text, a picture in it standing as [120] by its width */
const blocks = (made: Editor) => {
  const out: string[] = []
  made.state.doc.forEach((block) => {
    if (block.type.name !== 'docParagraph') return void out.push(`<${block.type.name}>`)
    let line = ''
    block.forEach((node) => {
      line += node.type.name === 'docInlineImage' ? `[${node.attrs.widthPx}]` : node.text
    })
    out.push(line)
  })
  return out
}

describe('a picture inserted with the caret in text', () => {
  it('goes between the letters of the one paragraph, the caret after it', () => {
    const made = open([para('Before after'), para('Next')])
    made.commands.setTextSelection(8)
    expect(insertPictureAtSelection(made, picture())).toBe(true)
    expect(blocks(made)).toEqual(['Before [120]after', 'Next'])
    const { selection } = made.state
    expect(selection).toBeInstanceOf(TextSelection)
    expect(selection.empty).toBe(true)
    expect(selection.from).toBe(9)
    // typing goes on right after the picture
    made.commands.insertContent('x')
    expect(blocks(made)).toEqual(['Before [120]xafter', 'Next'])
  })

  it('is left selected by Insert > Picture, and the next one takes its place', () => {
    const made = open([para('Before after')])
    made.commands.setTextSelection(8)
    expect(insertPictureAtSelection(made, picture(), true)).toBe(true)
    expect(blocks(made)).toEqual(['Before [120]after'])
    const { selection } = made.state
    expect(selection).toBeInstanceOf(NodeSelection)
    expect(selection.from).toBe(8)
    expect((selection as NodeSelection).node.type.name).toBe('docInlineImage')
    expect(insertPictureAtSelection(made, picture(90), true)).toBe(true)
    expect(blocks(made)).toEqual(['Before [90]after'])
  })

  it('takes the place of selected text, within a paragraph', () => {
    const made = open([para('Before after')])
    made.commands.setTextSelection({ from: 1, to: 8 })
    expect(insertPictureAtSelection(made, picture())).toBe(true)
    expect(blocks(made)).toEqual(['[120]after'])
    expect(made.state.selection.from).toBe(2)
  })

  it('takes the place of text selected across paragraphs, which become one', () => {
    const made = open([para('Before', { align: 'center' }), para('middle'), para('after')])
    made.commands.setTextSelection({ from: 4, to: 19 })
    expect(insertPictureAtSelection(made, picture(), true)).toBe(true)
    expect(blocks(made)).toEqual(['Bef[120]ter'])
    expect(made.state.doc.child(0).attrs.align).toBe('center')
    expect((made.state.selection as NodeSelection).node.type.name).toBe('docInlineImage')
    made.commands.undo()
    expect(blocks(made)).toEqual(['Before', 'middle', 'after'])
  })

  it('takes the place of the whole document when all of it is selected', () => {
    const made = open([para('Before'), floating, para('after')])
    made.commands.selectAll()
    expect(insertPictureAtSelection(made, picture())).toBe(true)
    expect(blocks(made)).toEqual(['[120]'])
    expect(made.state.selection.from).toBe(2)
  })

  it('goes into the first of the selected cells, which are emptied like typing over them', () => {
    const made = open([para('Above')])
    insertTableAt(made, 1, 2)
    const cells: number[] = []
    made.state.doc.descendants((node, pos) => {
      if (node.type.name === 'docTableCell') cells.push(pos)
    })
    made.view.dispatch(
      made.state.tr.setSelection(CellSelection.create(made.state.doc, cells[1], cells[0])),
    )
    expect(insertPictureAtSelection(made, picture(), true)).toBe(true)
    let row = made.state.doc.child(0)
    made.state.doc.descendants((node) => {
      if (node.type.name === 'docTableRow') row = node
    })
    expect(row.childCount).toBe(2)
    expect(row.child(0).child(0).child(0).type.name).toBe('docInlineImage')
    expect(row.child(1).child(0).childCount).toBe(0)
    expect((made.state.selection as NodeSelection).node.type.name).toBe('docInlineImage')
  })

  it.each([
    ['centred', { align: 'center' }],
    ['heading', { styleId: 'Heading1' }],
    ['indented', { indentLeft: 720, spaceBefore: 240 }],
  ])('keeps an empty %s paragraph and its formatting', (_, attrs) => {
    const made = open([para('Above'), para('', attrs), para('Below')])
    made.commands.setTextSelection(8)
    expect(made.state.selection.$from.parent.attrs).toMatchObject(attrs)
    expect(insertPictureAtSelection(made, picture())).toBe(true)
    expect(blocks(made)).toEqual(['Above', '[120]', 'Below'])
    expect(made.state.doc.child(1).attrs).toMatchObject(attrs)
    expect(made.state.selection.from).toBe(9)
    made.commands.undo()
    expect(blocks(made)).toEqual(['Above', '', 'Below'])
    expect(made.state.doc.child(1).attrs).toMatchObject(attrs)
  })

  it('goes in one undo step, selected or not', () => {
    for (const select of [false, true]) {
      const made = open([para('Before after')])
      made.commands.setTextSelection(8)
      const before = made.state.doc
      insertPictureAtSelection(made, picture(), select)
      made.commands.undo()
      expect(made.state.doc.eq(before)).toBe(true)
      expect(made.can().undo()).toBe(false)
      made.destroy()
    }
  })
})

describe('a picture inserted over a selected floating picture', () => {
  const select = (made: Editor, pos: number) =>
    made.view.dispatch(made.state.tr.setSelection(NodeSelection.create(made.state.doc, pos)))

  it('takes its place in a paragraph of its own, the caret after it', () => {
    const made = open([para('Above'), floating, para('Below')])
    select(made, 7)
    expect(insertPictureAtSelection(made, picture())).toBe(true)
    expect(blocks(made)).toEqual(['Above', '[120]', 'Below'])
    const { selection } = made.state
    expect(selection).toBeInstanceOf(TextSelection)
    expect(selection.from).toBe(9)
    expect(selection.$from.parent).toBe(made.state.doc.child(1))
    made.commands.undo()
    expect(blocks(made)).toEqual(['Above', '<docProtected>', 'Below'])
  })

  it('is selected there when asked, and several stand side by side', () => {
    const made = open([para('Above'), floating, para('Below')])
    select(made, 7)
    expect(insertPictureAtSelection(made, picture(), true)).toBe(true)
    expect(blocks(made)).toEqual(['Above', '[120]', 'Below'])
    expect(made.state.selection).toBeInstanceOf(NodeSelection)
    expect(made.state.selection.from).toBe(8)
    made.commands.undo()
    select(made, 7)
    expect(insertPicturesInLine(made, [picture(30), picture(40), picture(50)])).toBe(true)
    expect(blocks(made)).toEqual(['Above', '[30][40][50]', 'Below'])
    expect(made.state.selection.from).toBe(10)
    made.commands.undo()
    expect(blocks(made)).toEqual(['Above', '<docProtected>', 'Below'])
  })
})
