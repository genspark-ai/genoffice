import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  blocksKeepSlicing,
  changedTopLevelIndices,
  crossesPage,
  singleInlineEditIndex,
} from '../src/renderer/editor/pagination-fast-path'
import type { BlockBox, PageSlice } from '../src/renderer/pagination-types'

interface JsonNode {
  type: string
  attrs?: Record<string, unknown>
  content?: JsonNode[]
  text?: string
}

const text = (t: string): JsonNode => ({ type: 'text', text: t })
const para = (t: string): JsonNode => ({
  type: 'docParagraph',
  attrs: { docxIndex: null },
  content: [text(t)],
})

const liveEditors: Editor[] = []
afterEach(() => {
  for (const e of liveEditors.splice(0)) e.destroy()
})

function createEditor(content: JsonNode[]): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: { type: 'doc', content },
  })
  liveEditors.push(editor)
  return editor
}

/** doc position just inside the top-level block `index`, offset by `offset` chars */
function inside(editor: Editor, index: number, offset = 1): number {
  let pos = 0
  for (let i = 0; i < index; i++) pos += editor.state.doc.child(i).nodeSize
  return pos + offset
}

describe('singleInlineEditIndex', () => {
  it('returns the block index for typing inside one paragraph', () => {
    const editor = createEditor([para('first'), para('second'), para('third')])
    const tr = editor.state.tr.insertText('x', inside(editor, 1, 3))
    expect(singleInlineEditIndex(tr)).toBe(1)
  })

  it('accepts a deletion and a mark toggle inside one paragraph', () => {
    const editor = createEditor([para('hello world'), para('tail')])
    const del = editor.state.tr.delete(inside(editor, 0, 1), inside(editor, 0, 4))
    expect(singleInlineEditIndex(del)).toBe(0)
    const bold = editor.state.schema.marks.bold
    if (bold) {
      const mark = editor.state.tr.addMark(
        inside(editor, 0, 1),
        inside(editor, 0, 6),
        bold.create(),
      )
      expect(singleInlineEditIndex(mark)).toBe(0)
    }
  })

  it('rejects edits spanning two paragraphs', () => {
    const editor = createEditor([para('first'), para('second')])
    const tr = editor.state.tr.delete(inside(editor, 0, 4), inside(editor, 1, 3))
    expect(singleInlineEditIndex(tr)).toBeNull()
  })

  it('rejects a paragraph split (block count changes)', () => {
    const editor = createEditor([para('first'), para('second')])
    const tr = editor.state.tr.split(inside(editor, 0, 3))
    expect(singleInlineEditIndex(tr)).toBeNull()
  })

  it('rejects inserting a non-text inline node', () => {
    const editor = createEditor([para('first')])
    const br = editor.state.schema.nodes.hardBreak
    const tr = editor.state.tr.insert(inside(editor, 0, 3), br.create())
    expect(singleInlineEditIndex(tr)).toBeNull()
  })

  it('rejects attribute changes and decoration-only transactions', () => {
    const editor = createEditor([para('first'), para('second')])
    const attrs = editor.state.tr.setNodeMarkup(inside(editor, 1, 0), undefined, {
      docxIndex: null,
      align: 'center',
    })
    expect(singleInlineEditIndex(attrs)).toBeNull()
    const sel = editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 2))
    expect(singleInlineEditIndex(sel)).toBeNull()
  })
})

describe('singleInlineEditIndex in a table', () => {
  const cell = (t: string): JsonNode => ({ type: 'docTableCell', content: [para(t)] })
  const table = (...rows: string[][]): JsonNode => ({
    type: 'docTable',
    content: rows.map((cells) => ({ type: 'docTableRow', content: cells.map(cell) })),
  })
  /** position inside the first textblock holding `needle` */
  const at = (editor: Editor, needle: string): number => {
    let found = -1
    editor.state.doc.descendants((node, pos) => {
      if (found < 0 && node.isTextblock && node.textContent === needle) found = pos + 1
      return !node.isTextblock
    })
    return found
  }

  it('returns the table for text typed into one cell paragraph', () => {
    const editor = createEditor([para('before'), table(['one', 'two'], ['three', 'four'])])
    const tr = editor.state.tr.insertText('x', at(editor, 'three') + 2)
    expect(singleInlineEditIndex(tr)).toBe(1)
    const marked = editor.state.tr.addMark(
      at(editor, 'four'),
      at(editor, 'four') + 3,
      editor.schema.marks.bold.create(),
    )
    expect(singleInlineEditIndex(marked)).toBe(1)
  })

  it('takes marks set in several cells of the one table, and rejects a new row', () => {
    const editor = createEditor([table(['one', 'two'], ['three', 'four'])])
    const across = editor.state.tr.addMark(
      at(editor, 'one'),
      at(editor, 'two') + 2,
      editor.schema.marks.bold.create(),
    )
    expect(singleInlineEditIndex(across)).toBe(0)
    const row = editor.state.doc.child(0).child(0)
    const added = editor.state.tr.insert(1, row.copy(row.content))
    expect(singleInlineEditIndex(added)).toBeNull()
  })
})

describe('crossesPage', () => {
  const slices: PageSlice[] = [
    { start: 0, end: 900, section: 0 },
    { start: 900, end: 1800, section: 0 },
  ]
  it('is false for a block inside one page and for a page-leading block', () => {
    expect(crossesPage({ top: 100, height: 200 }, slices)).toBe(false)
    expect(crossesPage({ top: 900, height: 50 }, slices)).toBe(false)
    expect(crossesPage({ top: 850, height: 50 }, slices)).toBe(false)
  })
  it('is true when a boundary falls inside the block', () => {
    expect(crossesPage({ top: 850, height: 100 }, slices)).toBe(true)
  })
  it('is true when the seam between two columns of a page falls inside the block', () => {
    const columned: PageSlice[] = [
      {
        start: 0,
        end: 1800,
        section: 0,
        regions: [
          {
            top: 0,
            height: 900,
            section: 0,
            columns: [
              { start: 0, end: 900 },
              { start: 900, end: 1800 },
            ],
          },
        ],
      },
    ]
    expect(crossesPage({ top: 850, height: 100 }, columned)).toBe(true)
    // whole inside one column, or opening the second one
    expect(crossesPage({ top: 100, height: 200 }, columned)).toBe(false)
    expect(crossesPage({ top: 900, height: 50 }, columned)).toBe(false)
  })
})

describe('blocksKeepSlicing', () => {
  const slices: PageSlice[] = [{ start: 0, end: 900, section: 0 }]
  const el = (h: number, html = 'text'): HTMLElement => {
    const p = document.createElement('p')
    p.innerHTML = html
    p.getBoundingClientRect = () =>
      ({ height: h, width: 500, top: 0, left: 0, bottom: h, right: 500 }) as DOMRect
    return p
  }
  const box = (domHeight: number): BlockBox => ({ top: 100, height: domHeight + 8, domHeight })

  it('keeps the slicing when the edited block has the same height', () => {
    expect(blocksKeepSlicing([{ el: el(40), prev: box(40) }], slices, 1)).toBe(true)
    expect(blocksKeepSlicing([{ el: el(80), prev: box(40) }], slices, 2)).toBe(true)
  })
  it('rejects a paragraph cut at a column seam: its box keeps the height it had', () => {
    const columned: PageSlice[] = [
      {
        start: 0,
        end: 1800,
        section: 0,
        regions: [
          {
            top: 0,
            height: 900,
            section: 0,
            columns: [
              { start: 0, end: 900 },
              { start: 900, end: 1800 },
            ],
          },
        ],
      },
    ]
    const cut: BlockBox = { top: 860, height: 88, domHeight: 80 }
    // the same height as before, though a line was typed into its second column
    expect(blocksKeepSlicing([{ el: el(80), prev: cut }], columned, 1)).toBe(false)
    expect(blocksKeepSlicing([{ el: el(40), prev: box(40) }], columned, 1)).toBe(true)
  })
  it('rejects a paragraph turning empty or non-empty (column-balance quota)', () => {
    expect(
      blocksKeepSlicing([{ el: el(40), prev: { ...box(40), emptyPara: true } }], slices, 1),
    ).toBe(false)
    expect(blocksKeepSlicing([{ el: el(40, ''), prev: box(40) }], slices, 1)).toBe(false)
    expect(
      blocksKeepSlicing([{ el: el(40, ''), prev: { ...box(40), emptyPara: true } }], slices, 1),
    ).toBe(true)
  })
  it('keeps the slicing for a table that stands whole on its page at the same height', () => {
    const table = (h: number, html = '<tbody><tr><td><p>cell</p></td></tr></tbody>') => {
      const t = document.createElement('table')
      t.innerHTML = html
      t.getBoundingClientRect = () =>
        ({ height: h, width: 500, top: 0, left: 0, bottom: h, right: 500 }) as DOMRect
      return t
    }
    expect(blocksKeepSlicing([{ el: table(120), prev: box(120) }], slices, 1)).toBe(true)
    // taller, crossing a page, floating, or holding what pagination reads besides height
    expect(blocksKeepSlicing([{ el: table(140), prev: box(120) }], slices, 1)).toBe(false)
    expect(
      blocksKeepSlicing(
        [{ el: table(120), prev: { top: 850, height: 128, domHeight: 120 } }],
        slices.concat({ start: 900, end: 1800, section: 0 }),
        1,
      ),
    ).toBe(false)
    expect(
      blocksKeepSlicing([{ el: table(120), prev: { ...box(120), floatTable: true } }], slices, 1),
    ).toBe(false)
    const withNote = '<tbody><tr><td><p>a<sup class="doc-note-ref"></sup></p></td></tr></tbody>'
    expect(blocksKeepSlicing([{ el: table(120, withNote), prev: box(120) }], slices, 1)).toBe(false)
    const cut =
      '<tbody><tr><td><p>a</p></td></tr><tr class="page-gap page-gap-inline"></tr></tbody>'
    expect(blocksKeepSlicing([{ el: table(120, cut), prev: box(120) }], slices, 1)).toBe(false)
  })
  it('rejects a height change, geometry-bearing content and unmeasured blocks', () => {
    expect(blocksKeepSlicing([{ el: el(58), prev: box(40) }], slices, 1)).toBe(false)
    expect(blocksKeepSlicing([{ el: el(40, 'a<img>'), prev: box(40) }], slices, 1)).toBe(false)
    expect(blocksKeepSlicing([{ el: el(40), prev: { top: 100, height: 48 } }], slices, 1)).toBe(
      false,
    )
    expect(blocksKeepSlicing([], slices, 1)).toBe(false)
  })
})

describe('changedTopLevelIndices', () => {
  it('lists every top-level block whose attribute a transaction changed', () => {
    const editor = createEditor([para('first'), para('second'), para('third'), para('fourth')])
    const tr = editor.state.tr
    tr.setNodeAttribute(inside(editor, 3, 0), 'align', 'right')
    tr.setNodeAttribute(inside(editor, 1, 0), 'align', 'center')
    const indices = changedTopLevelIndices(tr)
    expect(indices?.slice().sort((a, b) => a - b)).toEqual([1, 3])
  })

  it('returns null for structural steps (insert, delete, text edit)', () => {
    const editor = createEditor([para('first'), para('second')])
    const inserted = editor.state.schema.nodes.docParagraph.create(
      { docxIndex: null },
      editor.state.schema.text('inserted'),
    )
    expect(changedTopLevelIndices(editor.state.tr.insert(0, inserted))).toBeNull()
    expect(
      changedTopLevelIndices(editor.state.tr.delete(inside(editor, 0, 1), inside(editor, 0, 3))),
    ).toBeNull()
    expect(changedTopLevelIndices(editor.state.tr.insertText('x', inside(editor, 1, 3)))).toBeNull()
  })
})
