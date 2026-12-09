import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import {
  builtInTableStyle,
  generateTableModelXml,
  parseDocx,
  type StyleInfo,
  type TableStyleDisplay,
} from '@genoffice/docx-engine'
import { afterEach, describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmTableToModel, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { setTableLookOption } from '../src/renderer/editor/table-properties'
import { insertRowsOrColumns } from '../src/renderer/editor/table-ops'
import { applyTableStyle, styleTableAt } from '../src/renderer/editor/table-style-apply'

const STYLE = 'GridTable4-Accent1'
const cell = (text: string, tcPr = '') =>
  `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`
const RED_LINES =
  '<w:tcBorders><w:top w:val="single" w:sz="18" w:space="0" w:color="FF0000"/>' +
  '<w:bottom w:val="single" w:sz="18" w:space="0" w:color="FF0000"/></w:tcBorders>'
const YELLOW = '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>'
/** a Word-styled table, as Word saves it: w:tblStyle and w:tblLook, one cell with
 *  lines of its own and one with its own shading */
const TABLE =
  `<w:tbl><w:tblPr><w:tblStyle w:val="${STYLE}"/><w:tblW w:w="0" w:type="auto"/>` +
  '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>' +
  '</w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  `<w:tr>${cell('h1')}${cell('h2')}</w:tr>` +
  `<w:tr>${cell('a', RED_LINES)}${cell('b', YELLOW)}</w:tr>` +
  `<w:tr>${cell('c')}${cell('d')}</w:tr></w:tbl>`

let editor: Editor | null = null
afterEach(() => {
  editor?.destroy()
  editor = null
})

async function open(): Promise<{ editor: Editor; display: TableStyleDisplay }> {
  const parsed = await parseDocx(
    await buildDocx({ bodyXml: TABLE, extraStylesXml: builtInTableStyle(STYLE)!.xml }),
  )
  const styles = parsed.styles as Map<string, StyleInfo>
  const display = styles.get(STYLE)!.tableDisplay!
  editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  editor.storage.tableStyleLayer.lookup = (id) => styles.get(id)?.tableDisplay
  return { editor, display }
}

function table(ed: Editor): PmNode {
  return ed.getJSON().content!.find((block) => block.type === 'docTable') as unknown as PmNode
}

function cellsOf(ed: Editor) {
  return table(ed).content!.map((row) => row.content!.map((c) => c.attrs!))
}

function caretIn(ed: Editor, text: string) {
  let at = -1
  ed.state.doc.descendants((node, pos) => {
    if (at < 0 && /^docTable(Cell|Header)$/.test(node.type.name) && node.textContent === text)
      at = pos
  })
  ed.view.dispatch(ed.state.tr.setSelection(TextSelection.near(ed.state.doc.resolve(at + 1))))
}

/** the w:tc's of the saved table, each cell's tcPr */
function savedTcPrs(ed: Editor): string[] {
  const xml = generateTableModelXml(pmTableToModel(table(ed)), TABLE)
  return [...xml.matchAll(/<w:tc>(?:<w:tcPr>(.*?)<\/w:tcPr>)?/g)].map((m) => m[1] ?? '')
}

describe('table style layer', () => {
  it("opens a styled table with the style's look apart from the cells' own", async () => {
    const { editor: ed, display } = await open()
    const cells = cellsOf(ed)
    expect(cells[0]![0]!.styleFill).toBe(display.firstRow!.fill)
    // nothing of the style is made the cells' own: only w:shd and w:tcBorders are
    expect(cells[0]![0]!.fill).toBeNull()
    expect(cells[1]![1]!.fill).toBe('FFFF00')
    expect(cells[1]![0]!.borders).toMatchObject({ top: { color: 'FF0000' } })
    expect(cells[2]![1]!.fill).toBeNull()
  })

  it('reopened, an option toggled and saved: the look follows, nothing is baked', async () => {
    const { editor: ed, display } = await open()
    caretIn(ed, 'c')
    setTableLookOption('firstRow', false)(ed.state, ed.view.dispatch)
    const cells = cellsOf(ed)
    // without a header row, row 1 is the first band
    expect(cells[0]![1]!.styleFill).toBe(display.band1Fill)
    // the header row's bold went with it; the first column keeps its own
    expect(cells[0]![1]!.bold).toBe(false)
    expect(cells[0]![0]!.bold).toBe(display.firstCol?.bold === true)
    const saved = savedTcPrs(ed)
    // the cells write only their own shading and lines
    expect(saved.filter((tcPr) => tcPr.includes('<w:shd'))).toEqual([
      expect.stringContaining('FFFF00'),
    ])
    expect(saved.filter((tcPr) => tcPr.includes('<w:tcBorders'))).toHaveLength(1)
    expect(generateTableModelXml(pmTableToModel(table(ed)), TABLE)).toContain('w:firstRow="0"')
  })

  it("applying a style clears an imported cell's own lines and shading, also on save", async () => {
    const { editor: ed, display } = await open()
    caretIn(ed, 'a')
    applyTableStyle(STYLE, display)(ed.state, ed.view.dispatch)
    const cells = cellsOf(ed)
    expect(cells[1]![1]!.fill).toBeNull()
    expect(cells[1]![0]!.borders).toEqual({})
    const saved = savedTcPrs(ed)
    expect(saved.some((tcPr) => tcPr.includes('<w:tcBorders'))).toBe(false)
    expect(saved.some((tcPr) => tcPr.includes('<w:shd'))).toBe(false)
    // nor are the style's own table lines written as the table's
    expect(generateTableModelXml(pmTableToModel(table(ed)), TABLE)).not.toContain('w:tblBorders')
  })

  it('a row inserted into a styled table takes its band and the last row moves', async () => {
    const { editor: ed, display } = await open()
    caretIn(ed, 'd')
    insertRowsOrColumns(1, 'below', 600)(ed.state, ed.view.dispatch)
    const cells = cellsOf(ed)
    expect(cells).toHaveLength(4)
    // rows 2 and 4 of the body are the first band, 3 the second
    expect(cells[3]![0]!.styleFill).toBe(display.band1Fill)
    expect(cells[2]![0]!.styleFill ?? null).toBe(display.band2Fill ?? null)
    // the table's lines are the style's, drawn for the new row too
    expect(table(ed).attrs!.bordersFromStyle).toBe(true)
  })

  it('Total Row follows the new last row', async () => {
    const { editor: ed, display } = await open()
    caretIn(ed, 'd')
    setTableLookOption('lastRow', true)(ed.state, ed.view.dispatch)
    expect(cellsOf(ed)[2]![1]!.bold).toBe(display.lastRow?.bold === true)
    insertRowsOrColumns(1, 'below', 600)(ed.state, ed.view.dispatch)
    const cells = cellsOf(ed)
    expect(cells[3]![1]!.bold).toBe(display.lastRow?.bold === true)
    expect(cells[2]![1]!.bold).toBe(false)
  })

  it("the AI's setTableStyle goes through the same path", async () => {
    const { editor: ed, display } = await open()
    let pos = -1
    ed.state.doc.descendants((node, p) => {
      if (pos < 0 && node.type.name === 'docTable') pos = p
    })
    const tr = styleTableAt(ed.state.tr, pos, STYLE, display)
    ed.view.dispatch(tr)
    const cells = cellsOf(ed)
    expect(cells[0]![0]!.styleFill).toBe(display.firstRow!.fill)
    expect(cells[1]![1]!.fill).toBeNull()
  })
})
