import { Editor } from '@tiptap/core'
import { createElement } from 'react'
import { renderToStaticMarkup } from 'react-dom/server'
import { TextSelection } from '@tiptap/pm/state'
import { CellSelection } from '@tiptap/pm/tables'
import {
  builtInTableStyle,
  generateTableModelXml,
  parseDocx,
  type StyleInfo,
  type TableStyleDisplay,
} from '@genoffice/docx-engine'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmTableToModel, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { setTableLookOption } from '../src/renderer/editor/table-properties'
import { insertRowsOrColumns } from '../src/renderer/editor/table-ops'
import { applyTableStyle, styleTableAt } from '../src/renderer/editor/table-style-apply'
import { setSelectionBorders } from '../src/renderer/editor/table-borders'
import { TableStyleThumb } from '../src/renderer/components/table-style-gallery'
import { DEFAULT_TABLE_LOOK } from '../src/renderer/editor/table-properties'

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

async function open(bodyXml = TABLE): Promise<{ editor: Editor; display: TableStyleDisplay }> {
  const parsed = await parseDocx(
    await buildDocx({ bodyXml, extraStylesXml: builtInTableStyle(STYLE)!.xml }),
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

  it('typing does not work the layer out again, in a cell or outside the table', async () => {
    const { editor: ed } = await open(TABLE + '<w:p><w:r><w:t>after</w:t></w:r></w:p>')
    const lookup = vi.fn(ed.storage.tableStyleLayer.lookup!)
    ed.storage.tableStyleLayer.lookup = lookup
    caretIn(ed, 'c')
    ed.commands.insertContent('x')
    ed.commands.setTextSelection(ed.state.doc.content.size - 1)
    ed.commands.insertContent('y')
    expect(ed.state.doc.textContent).toContain('aftery')
    expect(lookup).not.toHaveBeenCalled()
    caretIn(ed, 'd')
    insertRowsOrColumns(1, 'below', 600)(ed.state, ed.view.dispatch)
    expect(lookup).toHaveBeenCalled()
  })

  it("the table's own band size holds after an edit", async () => {
    const wide = TABLE.replace('<w:tblW ', '<w:tblStyleRowBandSize w:val="2"/><w:tblW ').replace(
      '</w:tbl>',
      `<w:tr>${cell('e')}${cell('f')}</w:tr></w:tbl>`,
    )
    const { editor: ed, display } = await open(wide)
    caretIn(ed, 'f')
    insertRowsOrColumns(1, 'below', 600)(ed.state, ed.view.dispatch)
    const fills = cellsOf(ed).map((row) => row[1]!.styleFill ?? null)
    // under the header: two rows of the first band, two of the second
    expect(fills.slice(1)).toEqual([
      display.band1Fill,
      display.band1Fill,
      display.band2Fill ?? null,
      display.band2Fill ?? null,
    ])
  })

  it('No Border on a styled table is saved in the cells, over the lines of the style', async () => {
    const { editor: ed } = await open()
    caretIn(ed, 'c')
    setSelectionBorders('none', { style: 'single', szEighths: 4, color: '000000' })(
      ed.state,
      ed.view.dispatch,
    )
    const saved = savedTcPrs(ed)
    expect(saved).toHaveLength(6)
    for (const tcPr of saved) expect(tcPr).toMatch(/<w:tcBorders>.*<w:top w:val="(none|nil)"/)
    const xml = generateTableModelXml(pmTableToModel(table(ed)), TABLE)
    expect(xml).not.toContain('w:tblBorders')
    // reopened, the table is the one that was saved: the style's lines, the cells' own over them
    const before = table(ed)
    ed.destroy()
    const { editor: reopened } = await open(xml)
    expect(table(reopened).attrs!.borders).toEqual(before.attrs!.borders)
    expect(cellsOf(reopened).map((row) => row.map((c) => c.borders))).toEqual(
      before.content!.map((row) => row.content!.map((c) => c.attrs!.borders)),
    )
  })

  it('No Border on some cells of a styled table also clears the facing side of the cells around them', async () => {
    const { editor: ed } = await open()
    let at = -1
    ed.state.doc.descendants((node, pos) => {
      if (/^docTable(Cell|Header)$/.test(node.type.name) && node.textContent === 'd') at = pos
    })
    ed.view.dispatch(ed.state.tr.setSelection(CellSelection.create(ed.state.doc, at)))
    setSelectionBorders('none', { style: 'single', szEighths: 4, color: '000000' })(
      ed.state,
      ed.view.dispatch,
    )
    const cells = cellsOf(ed)
    expect(cells[2]![1]!.borders).toMatchObject({ top: { style: 'nil' }, left: { style: 'nil' } })
    expect(cells[1]![1]!.borders).toEqual({ bottom: { style: 'nil' } })
    expect(cells[2]![0]!.borders).toEqual({ right: { style: 'nil' } })
    expect(cells[0]![0]!.borders).toBeNull()
    // the lines the table has from its style stay
    expect(table(ed).attrs!.borders).toMatchObject({ insideH: { style: 'single' } })
  })

  it("a preview draws the header's underline, a line its style gives the row above", async () => {
    const id = 'PlainTable2'
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: '<w:p/>', extraStylesXml: builtInTableStyle(id)!.xml }),
    )
    const display = (parsed.styles as Map<string, StyleInfo>).get(id)!.tableDisplay!
    const svg = (look: typeof DEFAULT_TABLE_LOOK) =>
      renderToStaticMarkup(createElement(TableStyleThumb, { display, look }))
    // the 5 cells of row 2 draw their top edge at y = 9 only for the header's underline
    const underline = /<line x1="\d+" x2="\d+" y1="9" y2="9" stroke="#7F7F7F"/g
    expect(
      svg({ ...DEFAULT_TABLE_LOOK, firstRow: true, bandedRows: false }).match(underline),
    ).toHaveLength(5)
    expect(
      svg({ ...DEFAULT_TABLE_LOOK, firstRow: false, bandedRows: false }).match(underline),
    ).toBeNull()
  })

  it("a preview draws the total row's double top over the single bottom of the band above", async () => {
    const id = 'ListTable3'
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: '<w:p/>', extraStylesXml: builtInTableStyle(id)!.xml }),
    )
    const display = (parsed.styles as Map<string, StyleInfo>).get(id)!.tableDisplay!
    const svg = (look: typeof DEFAULT_TABLE_LOOK) =>
      renderToStaticMarkup(createElement(TableStyleThumb, { display, look }))
    const doubled = /<line x1="\d+" x2="\d+" y1="(35\.1|36\.9)" y2="\1"/g
    const look = { ...DEFAULT_TABLE_LOOK, firstRow: true, bandedRows: true }
    expect(svg({ ...look, lastRow: true }).match(doubled)).toHaveLength(10)
    expect(svg({ ...look, lastRow: false }).match(doubled)).toBeNull()
  })
})
