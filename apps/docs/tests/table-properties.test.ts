import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import {
  builtInTableStyle,
  builtInTableStyleInfos,
  generateTableModelXml,
  parseDocx,
  saveDocx,
  upsertStyleXml,
} from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { describe, expect, it, vi } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import {
  blocksToPmDoc,
  pmDocToSavePlan,
  pmTableToModel,
  type PmNode,
} from '../src/renderer/editor/convert'
import {
  applyTableValue,
  measureWidthIn,
  tableValueOf,
} from '../src/renderer/components/TablePropertiesDialog'
import { insertRowsOrColumns } from '../src/renderer/editor/table-ops'
import { tblPrRestoreAttrs } from '../src/renderer/editor/prop-change-restore'
import { applyTableStyle } from '../src/renderer/editor/table-style-apply'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  repeatHeaderState,
  setTableAutoFit,
  setTableLookOption,
  toggleRepeatHeaderRows,
  updateSelectedTableAttrs,
} from '../src/renderer/editor/table-properties'
import {
  setSelectedColumnPreferredWidth,
  pinRenderedColumnWidths,
  shareColumnWidths,
} from '../src/renderer/editor/table-sizing'

const TABLE =
  '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/>' +
  '<w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="autofit"/>' +
  '<w:tblCellMar><w:left w:w="120" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar>' +
  '<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>' +
  '</w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  '<w:tr><w:trPr><w:tblHeader/></w:trPr>' +
  '<w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>' +
  '<w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr>' +
  '<w:tr><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>' +
  '<w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'

const TABLE_WITH_BORDERS = TABLE.replace(
  '<w:tblLayout w:type="autofit"/>',
  '<w:tblBorders><w:top w:val="single" w:sz="12" w:space="0" w:color="FF0000"/></w:tblBorders><w:tblLayout w:type="autofit"/>',
)

/** document position of the cell whose text is `text` */
function cellPos(editor: Editor, text: string): number {
  let found = -1
  editor.state.doc.descendants((node, pos) => {
    if (found < 0 && /^docTable(Cell|Header)$/.test(node.type.name) && node.textContent === text)
      found = pos
  })
  return found
}

async function openTable(): Promise<Editor> {
  const parsed = await parseDocx(await buildDocx({ bodyXml: TABLE }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  let firstCell = -1
  editor.state.doc.descendants((node, pos) => {
    if (
      firstCell < 0 &&
      (node.type.name === 'docTableCell' || node.type.name === 'docTableHeader')
    ) {
      firstCell = pos
    }
  })
  editor.view.dispatch(
    editor.state.tr.setSelection(TextSelection.near(editor.state.doc.resolve(firstCell + 1))),
  )
  return editor
}

describe('editable table properties', () => {
  it('loads AutoFit, margins, style options, and repeat-header state', async () => {
    const editor = await openTable()
    const table = editor.getJSON().content![0] as unknown as PmNode
    expect(table.attrs).toMatchObject({
      tblAutoFit: 'window',
      cellMar: { left: 120, right: 120 },
      tblLook: {
        firstRow: true,
        lastRow: false,
        firstColumn: true,
        lastColumn: false,
        bandedRows: true,
        bandedColumns: false,
      },
    })
    expect(table.content![0].attrs).toMatchObject({ repeatHeader: true })
    expect(repeatHeaderState(editor.state)).toEqual({ enabled: true, active: true })
    editor.destroy()
  })

  it('toggles leading header rows and persists the edited model flag', async () => {
    const editor = await openTable()
    expect(toggleRepeatHeaderRows()(editor.state, editor.view.dispatch)).toBe(true)
    const table = editor.getJSON().content![0] as unknown as PmNode
    expect(table.content![0].attrs).toMatchObject({
      repeatHeader: false,
      repeatHeaderEdited: true,
    })
    expect(pmTableToModel(table as PmNode).repeatHeaderRows).toEqual([false, null])
    editor.destroy()
  })

  it('switches all three AutoFit modes and materializes a fixed grid', async () => {
    const editor = await openTable()
    expect(setTableAutoFit('contents', 600)(editor.state, editor.view.dispatch)).toBe(true)
    let table = editor.getJSON().content![0] as unknown as PmNode
    expect(table.attrs).toMatchObject({
      tblAutoFit: 'contents',
      tblAutoFitEdited: true,
      widthPx: null,
      widthPct: null,
      colWidthsPct: null,
    })

    expect(setTableAutoFit('window', 600)(editor.state, editor.view.dispatch)).toBe(true)
    expect((editor.getJSON().content![0] as unknown as PmNode).attrs).toMatchObject({
      tblAutoFit: 'window',
      widthPct: 100,
    })

    expect(setTableAutoFit('fixed', 600)(editor.state, editor.view.dispatch)).toBe(true)
    table = editor.getJSON().content![0] as unknown as PmNode
    expect(table.attrs).toMatchObject({ tblAutoFit: 'fixed', widthPct: null })
    expect(table.content![0].content![0].attrs?.colwidth).toEqual([300])
    expect(pmTableToModel(table as PmNode).autoFit).toBe('fixed')
    editor.destroy()
  })

  it("AutoFit Window drops the table's indent, as Word does", async () => {
    // Word probe 2026-11-23: a fixed 8800-twip table with tblInd -108 on a 9638
    // column becomes pct 5000 with no w:tblInd, its border on both margins
    const indented = TABLE.replace(
      '<w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="autofit"/>',
      '<w:tblW w:w="6000" w:type="dxa"/><w:tblInd w:w="-108" w:type="dxa"/>' +
        '<w:tblLayout w:type="fixed"/>',
    )
    const parsed = await parseDocx(await buildDocx({ bodyXml: indented }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const before = editor.getJSON().content![0] as unknown as PmNode
    expect(before.attrs).toMatchObject({ indentTwips: -108, tblIndentEdited: false })
    expect(pmTableToModel(before).indentTwips).toBeUndefined()
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.near(editor.state.doc.resolve(4))),
    )

    expect(setTableAutoFit('window', 600)(editor.state, editor.view.dispatch)).toBe(true)
    const table = editor.getJSON().content![0] as unknown as PmNode
    expect(table.attrs).toMatchObject({ indentTwips: null, tblIndentEdited: true, widthPct: 100 })
    expect(editor.view.dom.querySelector('table')!.getAttribute('style')).not.toContain(
      'margin-left',
    )
    const model = pmTableToModel(table)
    expect(model).toMatchObject({ autoFit: 'window', indentTwips: 0 })
    const xml = generateTableModelXml(model, indented)
    expect(xml).not.toContain('w:tblInd')
    expect(xml).toContain('<w:tblW w:w="5000" w:type="pct"/>')
    editor.destroy()
  })

  it('AutoFit Contents keeps the fitted columns for the save', async () => {
    const editor = await openTable()
    expect(setTableAutoFit('contents', 600)(editor.state, editor.view.dispatch)).toBe(true)
    // jsdom lays nothing out: the browser's fitted widths are stood in per column
    const fitted = new Map([
      ['A', 75],
      ['B', 190],
      ['C', 75],
      ['D', 190],
    ])
    const spy = vi.spyOn(HTMLElement.prototype, 'offsetWidth', 'get').mockImplementation(function (
      this: HTMLElement,
    ) {
      return fitted.get(this.textContent ?? '') ?? 0
    })
    try {
      expect(pinRenderedColumnWidths(editor.view)).toBe(true)
    } finally {
      spy.mockRestore()
    }
    const table = editor.getJSON().content![0] as unknown as PmNode
    expect(table.attrs).toMatchObject({ tblAutoFit: 'contents', widthPx: null })
    expect(table.content!.map((row) => row.content!.map((cell) => cell.attrs?.colwidth))).toEqual([
      [[75], [190]],
      [[75], [190]],
    ])
    const model = pmTableToModel(table)
    expect(model).toMatchObject({ autoFit: 'contents', colWidthsTwips: [1125, 2850] })
    const xml = generateTableModelXml(model, TABLE)
    expect(xml).toContain('<w:tblW w:w="0" w:type="auto"/>')
    expect(xml).toContain('<w:gridCol w:w="1125"/><w:gridCol w:w="2850"/>')
    editor.destroy()
  })

  it('updates cell margins, floating position, and table style options', async () => {
    const editor = await openTable()
    expect(
      updateSelectedTableAttrs({
        cellMar: { top: 40, right: 100, bottom: 50, left: 110 },
        cellMarEdited: true,
        tblFloat: 'left',
        tblFloatXTwips: 720,
        tblFloatYTwips: 360,
        tblFloatHorzAnchor: 'margin',
        tblFloatVertAnchor: 'text',
        tblFloatDistance: { top: 60, right: 120, bottom: 70, left: 130 },
        tblFloatEdited: true,
      })(editor.state, editor.view.dispatch),
    ).toBe(true)
    expect(setTableLookOption('lastRow', true)(editor.state, editor.view.dispatch)).toBe(true)

    const table = editor.getJSON().content![0] as PmNode
    const model = pmTableToModel(table)
    expect(model.cellMarTwips).toEqual({ top: 40, right: 100, bottom: 50, left: 110 })
    expect(model.floatSide).toBe('left')
    expect(model.floatPos).toMatchObject({
      xTwips: 720,
      yTwips: 360,
      horzAnchor: 'margin',
      vertAnchor: 'text',
    })
    expect(model.tableLook?.lastRow).toBe(true)
    editor.destroy()
  })

  it('positions a right AutoFit float without restoring fixed widthPx', async () => {
    const editor = await openTable()
    expect(setTableAutoFit('contents', 600)(editor.state, editor.view.dispatch)).toBe(true)
    expect(
      updateSelectedTableAttrs({
        tblFloat: 'right',
        tblFloatSource: 'right',
        tblFloatXTwips: 3000,
        tblFloatWidthPx: 240,
        tblFloatEdited: true,
      })(editor.state, editor.view.dispatch),
    ).toBe(true)

    const table = editor.state.doc.firstChild!
    expect(table.attrs).toMatchObject({
      tblAutoFit: 'contents',
      widthPx: null,
      tblFloatWidthPx: 240,
    })
    const spec = editor.schema.nodes.docTable.spec.toDOM!(table) as [string, Record<string, string>]
    expect(spec[1].class).toContain('doc-table-autofit-contents')
    expect(spec[1].style).toContain('width:auto')
    expect(spec[1].style).toContain(
      'margin-right:max(0px,calc(var(--doc-content-w,100%) - 200.0px - 240.0px))',
    )
    editor.destroy()
  })

  it('keeps a pagination-suppressed float in the saved table model', async () => {
    const editor = await openTable()
    expect(
      updateSelectedTableAttrs({
        tblFloat: null,
        tblFloatSource: 'right',
        tblFloatSuppressed: true,
        tblFloatXTwips: 4800,
        tblFloatYTwips: 240,
        tblFloatEdited: true,
      })(editor.state, editor.view.dispatch),
    ).toBe(true)

    const model = pmTableToModel(editor.getJSON().content![0] as unknown as PmNode)
    expect(model.floatSide).toBe('right')
    expect(model.floatPos).toMatchObject({ xTwips: 4800, yTwips: 240 })
    editor.destroy()
  })

  it("a built-in style clears the table's own formatting and keeps its look in the style", async () => {
    const editor = await openTable()
    // the table's own formatting first: a yellow cell, a red line, red table borders
    const red = { style: 'single', szEighths: 12, color: 'FF0000' }
    editor.view.dispatch(
      editor.state.tr
        .setNodeMarkup(0, undefined, {
          ...editor.state.doc.child(0).attrs,
          borders: { top: red, bottom: red, left: red, right: red },
        })
        .setNodeMarkup(cellPos(editor, 'C'), undefined, {
          ...editor.state.doc.nodeAt(cellPos(editor, 'C'))!.attrs,
          fill: 'FFFF00',
          borders: { bottom: red },
        }),
    )
    const display = (await builtInTableStyleInfos()).get('GridTable4-Accent1')!.tableDisplay
    expect(applyTableStyle('GridTable4-Accent1', display)(editor.state, editor.view.dispatch)).toBe(
      true,
    )
    let table = editor.getJSON().content![0] as unknown as PmNode
    expect(table.attrs).toMatchObject({
      tblStyleId: 'GridTable4-Accent1',
      tblLook: { firstRow: true, bandedRows: true },
      tblLookEdited: true,
      // the table's lines are the style's: drawn, and not saved as its own
      borders: display!.borders,
      bordersFromStyle: true,
    })
    // Word's "Apply and Clear Formatting": the cells' own formatting is gone ...
    const header = table.content![0].content![0].attrs!
    const banded = table.content![1].content![0].attrs!
    // (an empty set: no lines of its own, so the save drops any w:tcBorders)
    expect(banded).toMatchObject({ fill: null, borders: {} })
    // ... and the look is the style's, drawn but never saved in the cells
    expect(header).toMatchObject({ fill: null, styleFill: display!.firstRow!.fill })
    expect(header.styleBorders).toMatchObject({ top: { style: 'single' } })
    expect(banded.styleFill).toBe(display!.band1Fill)
    // drawn: jsdom normalizes the inline color to rgb()
    expect(editor.view.dom.querySelector('td')!.style.backgroundColor).toBe('rgb(21, 96, 130)')
    const model = pmTableToModel(table)
    expect(model).toMatchObject({ tblStyleId: 'GridTable4-Accent1', borders: {} })
    expect(
      model.rows.flat().every((cell) => !cell.fill && Object.keys(cell.borders ?? {}).length === 0),
    ).toBe(true)
    const xml = generateTableModelXml(model, TABLE_WITH_BORDERS)
    expect(xml).toContain('<w:tblStyle w:val="GridTable4-Accent1"/>')
    expect(xml).not.toContain('<w:tblBorders>')
    expect(xml).not.toMatch(/<w:shd |<w:tcBorders>/)

    expect(applyTableStyle(null, undefined)(editor.state, editor.view.dispatch)).toBe(true)
    table = editor.getJSON().content![0] as unknown as PmNode
    expect(table.attrs!.tblStyleId).toBeNull()
    expect(table.attrs).toMatchObject({ borders: {}, bordersFromStyle: false })
    expect(table.content![0].content![0].attrs).toMatchObject({
      fill: null,
      borders: {},
      styleFill: null,
      styleBorders: null,
    })
    editor.destroy()
  })

  it("Table Style Options move the style's look and keep the cells' own formatting", async () => {
    const editor = await openTable()
    const infos = await builtInTableStyleInfos()
    const display = infos.get('GridTable4-Accent1')!.tableDisplay
    editor.storage.tableStyleLayer.lookup = (id) => infos.get(id)?.tableDisplay
    applyTableStyle('GridTable4-Accent1', display)(editor.state, editor.view.dispatch)
    // a cell shaded after the style was applied
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(cellPos(editor, 'C'), undefined, {
        ...editor.state.doc.nodeAt(cellPos(editor, 'C'))!.attrs,
        fill: 'FFFF00',
      }),
    )
    // the style layer follows the option by itself
    setTableLookOption('firstRow', false)(editor.state, editor.view.dispatch)
    const table = editor.getJSON().content![0] as unknown as PmNode
    // without a header row, row 1 is the first band
    expect(table.content![0].content![0].attrs!.styleFill).toBe(display!.band1Fill)
    // the cell's own shading survives the option change
    expect(table.content![1].content![0].attrs!.fill).toBe('FFFF00')
    editor.destroy()
  })

  it("writes a built-in style into styles.xml as Word's own definition", () => {
    const grid = builtInTableStyle('GridTable4-Accent1')!
    const styles = upsertStyleXml(
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>',
      { styleId: grid.styleId, sourceXml: grid.xml },
    )
    expect(styles).toContain(
      '<w:style w:type="table" w:styleId="GridTable4-Accent1"><w:name w:val="Grid Table 4 Accent 1"/>',
    )
    expect(styles).toContain('<w:tblStylePr w:type="firstRow">')
  })

  it('drags a floating table handle into persisted x/y offsets', async () => {
    const editor = await openTable()
    updateSelectedTableAttrs({
      tblFloat: 'left',
      tblFloatSource: 'left',
      tblFloatXTwips: 0,
      tblFloatYTwips: 0,
      tblFloatEdited: true,
    })(editor.state, editor.view.dispatch)
    let firstCell = -1
    editor.state.doc.descendants((node, pos) => {
      if (
        firstCell < 0 &&
        (node.type.name === 'docTableCell' || node.type.name === 'docTableHeader')
      ) {
        firstCell = pos
      }
    })
    vi.spyOn(editor.view, 'posAtCoords').mockReturnValue({ pos: firstCell, inside: firstCell })
    editor.view.dom.dispatchEvent(
      new MouseEvent('mousemove', { bubbles: true, clientX: 10, clientY: 10 }),
    )
    const handle =
      editor.view.dom.parentElement!.querySelector<HTMLButtonElement>('.doc-table-handle')!
    handle.dispatchEvent(
      new MouseEvent('mousedown', { bubbles: true, button: 0, clientX: 10, clientY: 10 }),
    )
    window.dispatchEvent(new MouseEvent('mousemove', { clientX: 40, clientY: 30 }))
    window.dispatchEvent(new MouseEvent('mouseup', { clientX: 40, clientY: 30 }))

    expect((editor.getJSON().content![0] as unknown as PmNode).attrs).toMatchObject({
      tblFloatXTwips: 450,
      tblFloatYTwips: 300,
      tblFloatEdited: true,
    })
    editor.destroy()
  })

  it('shares a table between its columns by percent without changing its width', () => {
    expect(shareColumnWidths([200, 200, 200], 0, 1, 50)).toEqual([300, 150, 150])
    expect(shareColumnWidths([100, 300], 1, 2, 25)).toEqual([300, 100])
    // the other columns keep their minimum
    expect(shareColumnWidths([200, 200], 0, 1, 100)).toEqual([360, 40])
    expect(shareColumnWidths([200, 200], 0, 2, 30)).toEqual([200, 200])
  })

  it('a column measured in percent is written as a pct w:tcW and read back as one', async () => {
    const editor = await openTable()
    expect(
      setSelectedColumnPreferredWidth({ pct: 30 }, 600)(editor.state, editor.view.dispatch),
    ).toBe(true)
    let table = editor.getJSON().content![0] as unknown as PmNode
    expect(table.content!.map((row) => row.content![0].attrs?.widthPct)).toEqual([true, true])
    expect(table.content!.map((row) => row.content![1].attrs?.widthPct)).toEqual([false, false])
    // the table stays the share of the page it was
    expect(table.attrs).toMatchObject({ widthPct: 100, tblAutoFit: 'window' })
    expect((table.attrs!.colWidthsPct as number[]).map(Math.round)).toEqual([30, 70])
    const xml = generateTableModelXml(pmTableToModel(table as PmNode))
    expect(xml.match(/<w:tcW [^>]*>/g)).toEqual([
      '<w:tcW w:w="1500" w:type="pct"/>',
      expect.stringContaining('w:type="dxa"'),
      '<w:tcW w:w="1500" w:type="pct"/>',
      expect.stringContaining('w:type="dxa"'),
    ])
    const reread = await parseDocx(await buildDocx({ bodyXml: xml }))
    expect(reread.blocks[0].table!.rows.map((row) => row.map((cell) => !!cell.widthPct))).toEqual([
      [true, false],
      [true, false],
    ])

    // measuring in a length again drops the percent
    expect(
      setSelectedColumnPreferredWidth({ px: 120 }, 600)(editor.state, editor.view.dispatch),
    ).toBe(true)
    table = editor.getJSON().content![0] as unknown as PmNode
    expect(table.content![0].content![0].attrs).toMatchObject({ widthPct: false, colwidth: [120] })
    expect(generateTableModelXml(pmTableToModel(table as PmNode))).not.toContain('w:type="pct"/>')
    editor.destroy()
  })

  it('Measure in restates the typed width in the unit switched to', () => {
    const width = { cm: 4, pct: 50, inPct: false, tableCm: 16 }
    expect(measureWidthIn(width, true)).toMatchObject({ inPct: true, pct: 25, cm: 4 })
    expect(measureWidthIn({ ...width, inPct: true, pct: 75 }, false)).toMatchObject({
      inPct: false,
      cm: 12,
    })
    expect(measureWidthIn(width, false)).toEqual(width)
  })
})

describe('Table direction', () => {
  const tableOf = (editor: Editor) => editor.getJSON().content![0] as unknown as PmNode
  const setDirection = (editor: Editor, rtl: boolean) =>
    applyTableValue(
      editor,
      { ...tableValueOf(editor.getAttributes('docTable')), rtl },
      new Set(['direction'] as const),
      600,
    )
  const firstRow = (editor: Editor) => {
    const texts: string[] = []
    editor.state.doc.firstChild!.firstChild!.forEach((cell) => texts.push(cell.textContent))
    return texts
  }

  it('an untouched table says nothing about its direction on save', async () => {
    const editor = await openTable()
    expect(tableValueOf(editor.getAttributes('docTable')).rtl).toBe(false)
    expect(pmTableToModel(tableOf(editor))).not.toHaveProperty('bidiVisual')
    // picking the direction it already has is not an edit
    setDirection(editor, false)
    expect(tableOf(editor).attrs).toMatchObject({ bidiVisual: false, bidiVisualEdited: false })
    editor.destroy()
  })

  it('right-to-left mirrors the columns, is written as w:bidiVisual, and undoes in one step', async () => {
    const editor = await openTable()
    setDirection(editor, true)
    expect(tableOf(editor).attrs).toMatchObject({ bidiVisual: true, bidiVisualEdited: true })
    expect(editor.view.dom.querySelector('table')?.getAttribute('dir')).toBe('rtl')
    expect(tableValueOf(editor.getAttributes('docTable')).rtl).toBe(true)
    const xml = generateTableModelXml(pmTableToModel(tableOf(editor)), TABLE)
    // CT_TblPr order: after the style, before the width
    expect(xml).toContain('<w:tblStyle w:val="TableGrid"/><w:bidiVisual/><w:tblW ')

    editor.commands.undo()
    expect(tableOf(editor).attrs).toMatchObject({ bidiVisual: false, bidiVisualEdited: false })
    expect(editor.view.dom.querySelector('table')?.hasAttribute('dir')).toBe(false)
    editor.destroy()
  })

  it('left-to-right takes w:bidiVisual out of a table that had it', async () => {
    const rtl = TABLE.replace('<w:tblW ', '<w:bidiVisual/><w:tblW ')
    const parsed = await parseDocx(await buildDocx({ bodyXml: rtl }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    editor.view.dispatch(
      editor.state.tr.setSelection(
        TextSelection.near(editor.state.doc.resolve(cellPos(editor, 'A') + 1)),
      ),
    )
    expect(tableValueOf(editor.getAttributes('docTable')).rtl).toBe(true)
    setDirection(editor, false)
    const xml = generateTableModelXml(pmTableToModel(tableOf(editor)), rtl)
    expect(xml).not.toContain('w:bidiVisual')
    editor.destroy()
  })

  it('a save writes the direction when it is the only change to the table', async () => {
    const savedXml = async (bodyXml: string, rtl: boolean) => {
      const parsed = await parseDocx(await buildDocx({ bodyXml }))
      const editor = new Editor({
        element: document.createElement('div'),
        extensions: editorExtensions,
        content: blocksToPmDoc(parsed.blocks) as never,
      })
      editor.view.dispatch(
        editor.state.tr.setSelection(
          TextSelection.near(editor.state.doc.resolve(cellPos(editor, 'A') + 1)),
        ),
      )
      setDirection(editor, rtl)
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const zip = await JSZip.loadAsync(await saveDocx(parsed, plan.saveBlocks))
      editor.destroy()
      return zip.file('word/document.xml')!.async('string')
    }
    expect(await savedXml(TABLE, true)).toContain('<w:bidiVisual/>')
    expect(
      await savedXml(TABLE.replace('<w:tblW ', '<w:bidiVisual/><w:tblW '), false),
    ).not.toContain('w:bidiVisual')
  })

  it('rejecting a tracked table change puts the recorded direction back', () => {
    expect(tblPrRestoreAttrs('<w:tblPr><w:bidiVisual/></w:tblPr>')).toMatchObject({
      bidiVisual: true,
      bidiVisualEdited: true,
    })
    expect(tblPrRestoreAttrs('<w:tblPr><w:jc w:val="center"/></w:tblPr>').bidiVisual).toBe(false)
  })

  it('Insert Left and Right put the column on that side of the screen', async () => {
    const editor = await openTable()
    setDirection(editor, true)
    // right-to-left: the column left of A is the one after it
    expect(insertRowsOrColumns(1, 'left', 600)(editor.state, editor.view.dispatch)).toBe(true)
    expect(firstRow(editor)).toEqual(['A', '', 'B'])
    expect(insertRowsOrColumns(1, 'right', 600)(editor.state, editor.view.dispatch)).toBe(true)
    expect(firstRow(editor)).toEqual(['', 'A', '', 'B'])
    editor.destroy()
  })
})
