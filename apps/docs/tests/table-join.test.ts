import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import JSZip from 'jszip'
import { TextSelection } from '@tiptap/pm/state'
import { TableMap } from '@tiptap/pm/tables'
import type { Node as PmNode } from '@tiptap/pm/model'
import { parseDocx, saveDocx, type TableModel } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  blocksToPmDoc,
  pmDocToSavePlan,
  type PmNode as JsonNode,
} from '../src/renderer/editor/convert'
import { joinTables, splitTableAtSelection } from '../src/renderer/editor/table-ops'
import type { TrackChangesStorage } from '../src/renderer/editor/revisions'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

const editors = new Set<Editor>()
afterEach(() => {
  for (const e of editors) e.destroy()
  editors.clear()
})

const cellXml = (text: string, tcPr = '') =>
  `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`

/** cells named <name><row><col>; one grid column per width (twips) */
function tableXml(
  name: string,
  rows: number,
  widths: number[],
  opts: {
    tblPr?: string
    trPr?: Record<number, string>
    tcPr?: Record<string, string>
    tblPrEx?: Record<number, string>
    bare?: boolean
  } = {},
): string {
  const grid = widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')
  const body = Array.from({ length: rows }, (_, r) => {
    const cells = widths
      .map((w, c) => {
        const text = `${name}${r + 1}${c + 1}`
        return cellXml(text, `<w:tcW w:w="${w}" w:type="dxa"/>${opts.tcPr?.[text] ?? ''}`)
      })
      .join('')
    return `<w:tr>${opts.tblPrEx?.[r] ?? ''}${opts.trPr?.[r] ?? ''}${cells}</w:tr>`
  }).join('')
  return `<w:tbl><w:tblPr>${opts.bare ? '' : '<w:tblStyle w:val="TableGrid"/>'}<w:tblW w:w="0" w:type="auto"/>${opts.tblPr ?? ''}</w:tblPr><w:tblGrid>${grid}</w:tblGrid>${body}</w:tbl>`
}

const para = (text = '') => (text ? `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>` : '<w:p/>')

const twoTables = (lower = tableXml('b', 2, [2000, 2000]), between = para()) =>
  para('top') + tableXml('a', 2, [2000, 2000]) + between + lower + para('end')

async function open(bodyXml: string) {
  const parsed = await parseDocx(await buildDocx({ bodyXml }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  editors.add(editor)
  return { editor, parsed }
}

const shape = (editor: Editor): string => {
  const out: string[] = []
  editor.state.doc.forEach((node) =>
    out.push(node.type.name === 'docTable' ? `table${node.childCount}` : 'p'),
  )
  return out.join(' ')
}

function tables(editor: Editor): Array<{ node: PmNode; pos: number }> {
  const out: Array<{ node: PmNode; pos: number }> = []
  editor.state.doc.forEach((node, pos) => {
    if (node.type.name === 'docTable') out.push({ node, pos })
  })
  return out
}

/** the blocks between the first two tables: [start of the first, end of the last] */
function gapRange(editor: Editor): [number, number] {
  const [upper, lower] = tables(editor)
  return [upper.pos + upper.node.nodeSize, lower.pos]
}

function caretInGap(editor: Editor) {
  const [from] = gapRange(editor)
  editor.view.dispatch(
    editor.state.tr.setSelection(TextSelection.create(editor.state.doc, from + 1)),
  )
}

/** per row: [text, colspan] of each cell, gaps as '~' */
function rowsOf(table: PmNode): Array<Array<[string, number]>> {
  const out: Array<Array<[string, number]>> = []
  table.forEach((row) => {
    const cells: Array<[string, number]> = []
    row.forEach((cell) =>
      cells.push([cell.attrs.gridGap ? '~' : cell.textContent, cell.attrs.colspan as number]),
    )
    out.push(cells)
  })
  return out
}

const caretCellText = (editor: Editor): string => {
  const $from = editor.state.selection.$from
  for (let depth = $from.depth; depth > 0; depth--)
    if ($from.node(depth).type.name.startsWith('docTableCell')) return $from.node(depth).textContent
  return ''
}

async function savedDocument(editor: Editor, parsed: Awaited<ReturnType<typeof parseDocx>>) {
  const plan = pmDocToSavePlan(editor.getJSON() as JsonNode, parsed.blocks)
  const bytes = await saveDocx(parsed, plan.saveBlocks)
  const zip = await JSZip.loadAsync(bytes)
  const xml = await zip.file('word/document.xml')!.async('string')
  return { xml, reparsed: await parseDocx(bytes) }
}

describe('deleting the paragraph between two tables joins them (genoffice#3312)', () => {
  for (const keyName of ['Delete', 'Backspace']) {
    it(`${keyName} in the empty paragraph: one table, one undo step back to two`, async () => {
      const { editor } = await open(twoTables())
      expect(shape(editor)).toBe('p table2 p table2 p')
      caretInGap(editor)
      editor.commands.keyboardShortcut(keyName)
      expect(shape(editor)).toBe('p table4 p')
      expect(rowsOf(tables(editor)[0].node).map((row) => row.map(([text]) => text))).toEqual([
        ['a11', 'a12'],
        ['a21', 'a22'],
        ['b11', 'b12'],
        ['b21', 'b22'],
      ])
      expect(caretCellText(editor)).toBe('b11')
      editor.commands.undo()
      expect(shape(editor)).toBe('p table2 p table2 p')
      editor.commands.redo()
      expect(shape(editor)).toBe('p table4 p')
    })
  }

  it('deleting or cutting a selection that covers every paragraph between them joins', async () => {
    for (const uiEvent of [null, 'cut']) {
      const { editor } = await open(twoTables(undefined, para('one') + para('two')))
      const [from, to] = gapRange(editor)
      const tr = editor.state.tr.delete(from, to)
      editor.view.dispatch(uiEvent ? tr.setMeta('uiEvent', uiEvent) : tr)
      expect(shape(editor)).toBe('p table4 p')
      editor.commands.undo()
      expect(shape(editor)).toBe('p table2 p p table2 p')
    }
  })

  it('removing only one of two paragraphs between them joins nothing', async () => {
    const { editor } = await open(twoTables(undefined, para('one') + para()))
    const [from, to] = gapRange(editor)
    editor.view.dispatch(editor.state.tr.delete(to - 2, to))
    expect(shape(editor)).toBe('p table2 p table2 p')
    expect(gapRange(editor)[0]).toBe(from)
  })

  it('is the inverse of Split Table', async () => {
    const { editor } = await open(para('top') + tableXml('a', 4, [2000, 3000]) + para('end'))
    const before = tables(editor)[0].node
    const cell = tables(editor)[0].pos + 1 + TableMap.get(before).map[2 * 2]
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.near(editor.state.doc.resolve(cell + 1))),
    )
    splitTableAtSelection()(editor.state, editor.view.dispatch)
    expect(shape(editor)).toBe('p table2 p table2 p')
    caretInGap(editor)
    editor.commands.keyboardShortcut('Delete')
    expect(shape(editor)).toBe('p table4 p')
    const after = tables(editor)[0].node
    expect(rowsOf(after)).toEqual(rowsOf(before))
    expect(after.attrs.colWidthsPct).toEqual(before.attrs.colWidthsPct)
    expect(after.attrs.widthPx).toBe(before.attrs.widthPx)
  })

  it('table properties come from the upper table; rows keep their own', async () => {
    const lower = tableXml('b', 2, [2000, 2000], {
      tblPr: '<w:jc w:val="center"/>',
      trPr: { 0: '<w:trPr><w:cantSplit/><w:trHeight w:val="700"/></w:trPr>' },
    })
    const { editor, parsed } = await open(twoTables(lower))
    const upperAttrs = tables(editor)[0].node.attrs
    expect(tables(editor)[1].node.attrs.tblAlign).toBe('center')
    caretInGap(editor)
    editor.commands.keyboardShortcut('Delete')
    const joined = tables(editor)[0].node
    expect(joined.attrs.tblAlign).toBe(upperAttrs.tblAlign)
    expect(joined.attrs.docxIndex).toBe(upperAttrs.docxIndex)
    expect(joined.child(2).attrs.heightTwips).toBe(700)
    expect(joined.child(2).attrs.cantSplit).toBe(true)

    const { xml, reparsed } = await savedDocument(editor, parsed)
    expect(xml.match(/<w:tbl>/g)).toHaveLength(1)
    expect(xml).not.toContain('w:val="center"')
    const table = reparsed.blocks.find((block) => block.table)!.table!
    expect(table.rows).toHaveLength(4)
    expect(table.rowHeightsTwips?.[2]).toBe(700)
    expect(table.rowCantSplit?.[2]).toBe(true)
  })

  it('different column layouts: a union grid, every row keeps its cell widths in the saved file', async () => {
    const { editor, parsed } = await open(twoTables(tableXml('b', 1, [3000, 500, 500])))
    caretInGap(editor)
    editor.commands.keyboardShortcut('Delete')
    const joined = tables(editor)[0].node
    // edges at 2000 | 3000 | 3500 | 4000 twips
    expect(rowsOf(joined)).toEqual([
      [
        ['a11', 1],
        ['a12', 3],
      ],
      [
        ['a21', 1],
        ['a22', 3],
      ],
      [
        ['b11', 2],
        ['b12', 1],
        ['b13', 1],
      ],
    ])
    expect(TableMap.get(joined).problems).toBeNull()

    const { xml, reparsed } = await savedDocument(editor, parsed)
    const table = reparsed.blocks.find((block) => block.table)!.table!
    const near = (twips: number[]) => twips.map((w) => Math.round(w / 100) * 100)
    expect(near(table.colWidthsTwips!)).toEqual([2000, 1000, 500, 500])
    expect(table.rows.map((row) => row.map((cell) => cell.colSpan ?? 1))).toEqual([
      [1, 3],
      [1, 3],
      [2, 1, 1],
    ])
    const cellWidths = [...xml.matchAll(/<w:tcW w:w="(\d+)"/g)].map((m) => Number(m[1]))
    expect(near(cellWidths)).toEqual([2000, 2000, 2000, 2000, 3000, 500, 500])
  })

  it('a narrower table keeps its width: its rows end in a grid gap, saved as w:gridAfter', async () => {
    const { editor, parsed } = await open(twoTables(tableXml('b', 1, [1000, 1000])))
    caretInGap(editor)
    editor.commands.keyboardShortcut('Delete')
    const joined = tables(editor)[0].node
    expect(rowsOf(joined)).toEqual([
      [
        ['a11', 2],
        ['a12', 1],
      ],
      [
        ['a21', 2],
        ['a22', 1],
      ],
      [
        ['b11', 1],
        ['b12', 1],
        ['~', 1],
      ],
    ])
    expect(joined.attrs.widthPx).toBe(tables(editor)[0].node.attrs.widthPx)
    const { xml } = await savedDocument(editor, parsed)
    expect(xml).toMatch(/<w:gridAfter w:val="1"\/>/)
    expect(xml.match(/<w:tc>/g)).toHaveLength(6)

    editor.commands.undo()
    const { editor: wide } = await open(
      para() + tableXml('a', 1, [1000, 1000]) + para() + tableXml('b', 1, [2000, 2000]),
    )
    caretInGap(wide)
    wide.commands.keyboardShortcut('Delete')
    expect(rowsOf(tables(wide)[0].node)).toEqual([
      [
        ['a11', 1],
        ['a12', 1],
        ['~', 1],
      ],
      [
        ['b11', 2],
        ['b12', 1],
      ],
    ])
  })

  it('a vertical merge at the edge of the narrower table: each of its rows still gets a gap', async () => {
    const merged = (text: string, kind: string) =>
      cellXml(text, `<w:tcW w:w="1000" w:type="dxa"/><w:vMerge${kind}/>`)
    const upper =
      '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>' +
      `<w:tr>${cellXml('a11')}${merged('a12', ' w:val="restart"')}</w:tr>` +
      `<w:tr>${cellXml('a21')}${merged('', '')}</w:tr></w:tbl>`
    const { editor, parsed } = await open(
      para() + upper + para() + tableXml('b', 1, [2000, 2000]) + para('end'),
    )
    caretInGap(editor)
    editor.commands.keyboardShortcut('Delete')
    const joined = tables(editor)[0].node
    expect(TableMap.get(joined).problems).toBeNull()
    expect(rowsOf(joined)).toEqual([
      [
        ['a11', 1],
        ['a12', 1],
        ['~', 1],
      ],
      [
        ['a21', 1],
        ['~', 1],
      ],
      [
        ['b11', 2],
        ['b12', 1],
      ],
    ])
    const { reparsed } = await savedDocument(editor, parsed)
    const table = reparsed.blocks.find((block) => block.table)!.table!
    expect(table.rows[0][1].vMerge).toBe('restart')
    expect(table.rows[1][1].vMerge).toBe('continue')
    expect(table.rows[2].filter((cell) => !cell.gridGap)).toHaveLength(2)
  })

  it('column edges a rounding apart count as one edge', () => {
    const table = (widths: number[], text: string): JsonNode => ({
      type: 'docTable',
      content: [
        {
          type: 'docTableRow',
          content: widths.map((w) => ({
            type: 'docTableCell',
            attrs: { colwidth: [w] },
            content: [{ type: 'docParagraph', content: [{ type: 'text', text }] }],
          })),
        },
      ],
    })
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [table([133, 133, 134], 'a'), table([134, 133, 133], 'b')],
      } as never,
    })
    editors.add(editor)
    const [upper, lower] = tables(editor)
    const joined = joinTables(upper.node, lower.node)!
    expect(TableMap.get(joined).width).toBe(3)
    expect(rowsOf(joined)[1].map(([, span]) => span)).toEqual([1, 1, 1])
  })
})

describe('tables that stay apart', () => {
  it('a document that already holds two tables side by side is left alone', async () => {
    const { editor, parsed } = await open(
      para('top') + tableXml('a', 1, [2000]) + tableXml('b', 1, [2000]) + para('end'),
    )
    expect(shape(editor)).toBe('p table1 table1 p')
    editor.commands.insertContentAt(2, 'x')
    const second = tables(editor)[1]
    editor.commands.insertContentAt(second.pos + 4, 'y')
    expect(shape(editor)).toBe('p table1 table1 p')
    const { xml } = await savedDocument(editor, parsed)
    expect(xml.match(/<w:tbl>/g)).toHaveLength(2)
  })

  it('deleting a table from between two it already touched joins nothing', async () => {
    const { editor } = await open(
      tableXml('a', 1, [2000]) + tableXml('b', 1, [2000]) + tableXml('c', 1, [2000]) + para('end'),
    )
    const middle = tables(editor)[1]
    editor.view.dispatch(editor.state.tr.delete(middle.pos, middle.pos + middle.node.nodeSize))
    expect(shape(editor)).toBe('table1 table1 p')
  })

  it('undoing a join does not join again', async () => {
    const { editor } = await open(twoTables())
    caretInGap(editor)
    editor.commands.keyboardShortcut('Delete')
    editor.commands.undo()
    editor.commands.insertContentAt(2, 'x')
    expect(shape(editor)).toBe('p table2 p table2 p')
  })

  it('with Track Changes on the paragraph stays as a pending deletion and nothing joins', async () => {
    for (const keyName of ['Delete', 'Backspace']) {
      const { editor } = await open(twoTables())
      const storage = editor.storage.trackChanges as TrackChangesStorage
      storage.enabled = true
      storage.author = 'Tester'
      caretInGap(editor)
      editor.commands.keyboardShortcut(keyName)
      expect(shape(editor)).toBe('p table2 p table2 p')
      expect(editor.state.doc.child(2).attrs.blockRevision).toMatchObject({ kind: 'del' })
    }
  })

  it('an AI edit or a history-less edit removing the paragraph joins nothing', async () => {
    for (const [meta, value] of [
      ['docsOps', { source: 'ai', ops: ['deleteBlock'] }],
      ['trackAuthor', 'AI'],
      ['addToHistory', false],
    ] as const) {
      const { editor } = await open(twoTables())
      const [from, to] = gapRange(editor)
      editor.view.dispatch(editor.state.tr.delete(from, to).setMeta(meta, value))
      expect(shape(editor)).toBe('p table2 table2 p')
    }
  })

  it('a floating table and tables of opposite direction are not joined', async () => {
    const floating = tableXml('b', 1, [2000, 2000], {
      tblPr:
        '<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:tblpY="1"/>',
    })
    const rtl = tableXml('b', 1, [2000, 2000], { tblPr: '<w:bidiVisual/>' })
    for (const lower of [floating, rtl]) {
      const { editor } = await open(twoTables(lower))
      const [from, to] = gapRange(editor)
      editor.view.dispatch(editor.state.tr.delete(from, to))
      expect(shape(editor)).toBe('p table2 table1 p')
    }
  })
})

type Line = { style: string; szEighths?: number; color?: string }
const lineKey = (line: Line | undefined): string =>
  line && line.style !== 'nil' && line.style !== 'none'
    ? `${line.style}/${line.szEighths ?? 4}/${line.color ?? 'auto'}`
    : ''

/** per row, per real cell: the lines, fill and left margin the reader resolves for it */
function drawnCells(table: TableModel): string[][] {
  return table.rows.map((row, r) => {
    const cells = row.filter((cell) => !cell.gridGap)
    return cells.map((cell, c) => {
      const b = table.borders ?? {}
      const own = (cell.borders ?? {}) as Record<string, Line | undefined>
      const sides = [
        own.top ?? (r === 0 ? b.top : b.insideH),
        own.left ?? (c === 0 ? b.left : b.insideV),
        own.bottom ?? (r === table.rows.length - 1 ? b.bottom : b.insideH),
        own.right ?? (c === cells.length - 1 ? b.right : b.insideV),
      ].map(lineKey)
      const fill = cell.fill ?? table.fill ?? ''
      const left = cell.cellMarTwips?.left ?? table.cellMarTwips?.left ?? 108
      return `${sides.join('|')} fill=${fill} left=${left}`
    })
  })
}

const tableModels = (parsed: Awaited<ReturnType<typeof parseDocx>>): TableModel[] =>
  parsed.blocks.filter((block) => block.table).map((block) => block.table!)

const side = (name: string, val = 'single', sz = 8, color = 'FF0000') =>
  val === 'nil'
    ? `<w:${name} w:val="nil"/>`
    : `<w:${name} w:val="${val}" w:sz="${sz}" w:space="0" w:color="${color}"/>`
const GRID = `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((name) => side(name)).join('')}</w:tblBorders>`
const BOX = `<w:tblBorders>${['top', 'left', 'bottom', 'right'].map((name) => side(name)).join('')}</w:tblBorders>`
const bare = (name: string, rows: number, tblPr = '', more: Parameters<typeof tableXml>[3] = {}) =>
  tableXml(name, rows, [2000, 2000], { ...more, tblPr, bare: true })

async function joinPair(upperXml: string, lowerXml: string) {
  const opened = await open(para('top') + upperXml + para() + lowerXml + para('end'))
  const before = tableModels(opened.parsed).map(drawnCells)
  const lowerBefore = tables(opened.editor)[1].node
  caretInGap(opened.editor)
  opened.editor.commands.keyboardShortcut('Delete')
  return { ...opened, before, lowerBefore }
}

describe('the lower table keeps its own look after the join', () => {
  it('a bordered table under a borderless one keeps its borders: drawn, saved as w:tblPrEx, read back the same', async () => {
    const { editor, parsed, before, lowerBefore } = await joinPair(bare('a', 2), bare('b', 2, GRID))
    expect(shape(editor)).toBe('p table4 p')
    const joined = tables(editor)[0].node
    expect(joined.attrs.borders).toBeNull()
    const red = { style: 'single', szEighths: 8, color: 'FF0000' }
    joined
      .child(2)
      .forEach((cell) =>
        expect(cell.attrs.borders).toEqual({ top: red, left: red, bottom: red, right: red }),
      )
    expect(joined.child(0).firstChild!.attrs.borders).toBeNull()
    expect(joined.child(0).attrs.rawTblPrEx).toBeNull()
    expect(joined.child(2).attrs.rawTblPrEx).toBe(`<w:tblPrEx>${GRID}</w:tblPrEx>`)
    const drawn = editor.view.dom.querySelectorAll('tr')[2]!.querySelector('td')!
    expect(drawn.getAttribute('style')).toContain('border-color: rgb(255, 0, 0)')

    const { xml, reparsed } = await savedDocument(editor, parsed)
    expect(xml.match(/<w:tblPrEx>/g)).toHaveLength(2)
    const [after] = tableModels(reparsed).map(drawnCells)
    expect(after).toEqual([...before[0], ...before[1]])

    editor.commands.undo()
    expect(shape(editor)).toBe('p table2 p table2 p')
    expect(tables(editor)[1].node.eq(lowerBefore)).toBe(true)
  })

  it('a borderless table under a bordered one does not pick up the upper borders', async () => {
    const { editor, parsed, before } = await joinPair(bare('a', 2, GRID), bare('b', 2))
    const joined = tables(editor)[0].node
    const nil = { style: 'nil' }
    expect(joined.child(3).firstChild!.attrs.borders).toEqual({
      top: nil,
      left: nil,
      bottom: nil,
      right: nil,
    })
    expect(joined.child(2).attrs.rawTblPrEx).toContain('<w:insideV w:val="nil"/>')
    const { reparsed } = await savedDocument(editor, parsed)
    const [after] = tableModels(reparsed).map(drawnCells)
    expect(after).toEqual([...before[0], ...before[1]])
  })

  it("the seam takes each half's inside line, as the reader resolves row exceptions: two boxes lose the line between them", async () => {
    const { editor, parsed, before } = await joinPair(bare('a', 2, BOX), bare('b', 2, BOX))
    // same borders on both: no exception, the upper table's properties cover every row
    expect(tables(editor)[0].node.child(2).attrs.rawTblPrEx).toBeNull()
    const { reparsed } = await savedDocument(editor, parsed)
    const [after] = tableModels(reparsed).map(drawnCells)
    const line = 'single/8/FF0000'
    expect(before[0][1][0]).toBe(`|${line}|${line}| fill= left=108`)
    expect(after[1][0]).toBe(`|${line}|| fill= left=108`)
    expect(before[1][0][0]).toBe(`${line}|${line}|| fill= left=108`)
    expect(after[2][0]).toBe(`|${line}|| fill= left=108`)
    expect(after[0]).toEqual(before[0][0])
    expect(after[3]).toEqual(before[1][1])
  })

  it("a grid under a box: the seam is the lower half's inside line, the rest is unchanged", async () => {
    const { editor, parsed, before } = await joinPair(bare('a', 2, BOX), bare('b', 2, GRID))
    const { reparsed } = await savedDocument(editor, parsed)
    const [after] = tableModels(reparsed).map(drawnCells)
    expect(after.slice(2)).toEqual(before[1])
    expect(after[0]).toEqual(before[0][0])
    // the upper table's bottom edge is now the joined table's, which the lower rows state themselves
    expect(after[1][0]).toBe('|single/8/FF0000|| fill= left=108')
    expect(editor.state.doc.childCount).toBe(3)
  })

  it('table shading and cell margins of the lower table stay on its rows', async () => {
    const look =
      '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/><w:tblCellMar><w:left w:w="300" w:type="dxa"/></w:tblCellMar>'
    const { editor, parsed, before } = await joinPair(
      bare('a', 2),
      bare('b', 2, look, {
        tcPr: { b12: '<w:shd w:val="clear" w:color="auto" w:fill="00FF00"/>' },
      }),
    )
    const joined = tables(editor)[0].node
    expect(joined.attrs.tblFill).toBeNull()
    expect(joined.attrs.cellMar).toBeNull()
    expect(joined.child(2).child(0).attrs.fill).toBe('FFFF00')
    expect(joined.child(2).child(1).attrs.fill).toBe('00FF00')
    expect(joined.child(2).child(0).attrs.cellMar).toEqual({
      top: 0,
      left: 300,
      bottom: 0,
      right: 108,
    })
    expect(joined.child(2).attrs.rawTblPrEx).toBe(
      '<w:tblPrEx><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="300" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPrEx>',
    )
    const { reparsed } = await savedDocument(editor, parsed)
    const [after] = tableModels(reparsed).map(drawnCells)
    expect(before[1][0]).toEqual(['||| fill=FFFF00 left=300', '||| fill=00FF00 left=300'])
    expect(after).toEqual([...before[0], ...before[1]])
  })

  it('a row that already states an exception keeps its own sides and gains the rest', async () => {
    const own = `<w:tblPrEx><w:tblBorders>${side('top', 'double', 6, 'auto')}</w:tblBorders><w:jc w:val="center"/></w:tblPrEx>`
    const { editor, parsed } = await joinPair(
      bare('a', 1),
      bare('b', 2, GRID, { tblPrEx: { 0: own } }),
    )
    const joined = tables(editor)[0].node
    const raw = joined.child(1).attrs.rawTblPrEx as string
    expect(raw).toBe(
      `<w:tblPrEx><w:jc w:val="center"/><w:tblBorders>${side('top', 'double', 6, 'auto')}${['left', 'bottom', 'right', 'insideH', 'insideV'].map((name) => side(name)).join('')}</w:tblBorders></w:tblPrEx>`,
    )
    expect(joined.child(1).firstChild!.attrs.borders.top).toMatchObject({ style: 'double' })
    expect(joined.child(1).firstChild!.attrs.borders.left).toMatchObject({ color: 'FF0000' })
    const { reparsed } = await savedDocument(editor, parsed)
    const [table] = tableModels(reparsed)
    expect(table.rows[1][0].borders?.top).toMatchObject({ style: 'double' })
    expect(table.rows[2][0].borders?.top).toMatchObject({ style: 'single', color: 'FF0000' })
  })

  it('pairs a row exception cannot keep apart stay two tables', async () => {
    const shaded = '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>'
    const spaced = '<w:tblCellSpacing w:w="40" w:type="dxa"/>'
    for (const [upper, lower] of [
      [bare('a', 2, shaded), bare('b', 2)],
      [bare('a', 2), bare('b', 2, spaced)],
    ]) {
      const { editor } = await joinPair(upper, lower)
      expect(shape(editor)).toBe('p table2 table2 p')
    }
  })
})

describe('header-row cells of the lower table', () => {
  it('become plain cells; the upper header row, the row flags and the saved rows are unchanged', async () => {
    const filled = '<w:shd w:val="clear" w:color="auto" w:fill="DDDDDD"/>'
    const header = (name: string) => ({
      tcPr: { [`${name}11`]: filled, [`${name}12`]: filled },
      trPr: { 0: '<w:trPr><w:tblHeader/></w:trPr>' },
    })
    const { editor, parsed } = await joinPair(
      bare('a', 2, '', header('a')),
      bare('b', 2, '', header('b')),
    )
    const typesOf = (table: PmNode) => {
      const out: string[] = []
      table.forEach((row) => out.push(row.firstChild!.type.name))
      return out
    }
    const joined = tables(editor)[0].node
    expect(typesOf(joined)).toEqual([
      'docTableHeader',
      'docTableCell',
      'docTableCell',
      'docTableCell',
    ])
    expect(joined.child(2).firstChild!.attrs.fill).toBe('DDDDDD')
    expect(joined.child(2).firstChild!.textContent).toBe('b11')
    expect(joined.child(2).attrs.repeatHeader).toBe(true)

    const { xml, reparsed } = await savedDocument(editor, parsed)
    const [table] = tableModels(reparsed)
    expect(table.repeatHeaderRows).toEqual([true, false, true, false])
    expect(table.rows.map((row) => row[0].fill ?? null)).toEqual(['DDDDDD', null, 'DDDDDD', null])
    expect(xml.match(/<w:tblHeader\/>/g)).toHaveLength(2)

    editor.commands.undo()
    expect(typesOf(tables(editor)[1].node)).toEqual(['docTableHeader', 'docTableCell'])
  })
})

describe('tables without a px grid', () => {
  /** the table as a percentage one: no cell px widths, shares on the table */
  const asPct = (table: PmNode, pct: number[]): PmNode => {
    const rows: PmNode[] = []
    table.forEach((row) => {
      const cells: PmNode[] = []
      row.forEach((cell) =>
        cells.push(cell.type.create({ ...cell.attrs, colwidth: null }, cell.content)),
      )
      rows.push(row.type.create(row.attrs, cells))
    })
    return table.type.create({ ...table.attrs, colWidthsPct: pct, widthPx: null }, rows)
  }

  it('rows keep their own shares when the two tables divide the width differently', async () => {
    const { editor } = await open(
      para('top') + tableXml('a', 1, [2000, 2000]) + para() + tableXml('b', 1, [2000, 2000]),
    )
    const [upper, lower] = tables(editor).map((t) => t.node)
    const joined = joinTables(asPct(upper, [30, 70]), asPct(lower, [50, 50]))!
    expect(TableMap.get(joined).width).toBe(3)
    expect(joined.child(0).child(0).attrs.colspan).toBe(1)
    expect(joined.child(1).child(0).attrs.colspan).toBe(2)
  })

  it('the same shares stay as they are declared', async () => {
    const { editor } = await open(
      para('top') + tableXml('a', 1, [2000, 2000]) + para() + tableXml('b', 1, [2000, 2000]),
    )
    const [upper, lower] = tables(editor).map((t) => t.node)
    const pct = [33.3, 66.7]
    const both = joinTables(asPct(upper, pct), asPct(lower, pct))!
    expect(both.attrs.colWidthsPct).toEqual(pct)
    const px = lower.type.create(lower.attrs, [
      lower.child(0).type.create(lower.child(0).attrs, [
        lower
          .child(0)
          .child(0)
          .type.create(
            { ...lower.child(0).child(0).attrs, colwidth: [208] },
            lower.child(0).child(0).content,
          ),
        lower
          .child(0)
          .child(1)
          .type.create(
            { ...lower.child(0).child(1).attrs, colwidth: [416] },
            lower.child(0).child(1).content,
          ),
      ]),
    ])
    const mixed = joinTables(asPct(upper, pct), px)!
    expect(TableMap.get(mixed).width).toBe(2)
    expect(mixed.attrs.colWidthsPct).toEqual(pct)
    expect(mixed.attrs.widthPx).toBeNull()
    expect(mixed.child(1).child(0).attrs.colwidth).toBeNull()
  })
})
