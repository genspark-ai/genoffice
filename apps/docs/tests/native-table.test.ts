import { Editor } from '@tiptap/core'
import {
  CellSelection,
  addColumnAfter,
  addRowAfter,
  columnResizingPluginKey,
  mergeCells,
  splitCell,
} from '@tiptap/pm/tables'
import { DOMSerializer } from '@tiptap/pm/model'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { describe, expect, it, vi } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import {
  blocksToPmDoc,
  pmDocToSavePlan,
  pmTableToModel,
  type PmNode,
} from '../src/renderer/editor/convert'
import { editorExtensions, rowHeightCss, tableRowEatCss } from '../src/renderer/editor/extensions'

/** Word default cell margins are 0 top/bottom; declared row heights carry them (2026-09-23 probe) */
const PAD = 'var(--doc-cell-pad-t,0px) + var(--doc-cell-pad-b,0px)'
import { renderTableSpec } from '../src/renderer/editor/protected-render'
import { collectRevisions, type TrackChangesStorage } from '../src/renderer/editor/revisions'
import {
  constrainSelectedTableWidth,
  constrainTableWidthAtCell,
  fitColumnWidths,
  setSelectedColumnWidth,
} from '../src/renderer/editor/table-sizing'

const TABLE =
  '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
  '<w:tr><w:tc><w:tcPr><w:shd w:fill="D9EAF7"/></w:tcPr><w:p><w:r><w:rPr>' +
  '<w:rFonts w:ascii="Calibri" w:eastAsia="Calibri"/><w:b/><w:color w:val="1F4E78"/>' +
  '</w:rPr><w:t>A</w:t></w:r></w:p></w:tc>' +
  '<w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr>' +
  '<w:tr><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc>' +
  '<w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'

function cellPositions(editor: Editor): number[] {
  const positions: number[] = []
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name === 'docTableCell' || node.type.name === 'docTableHeader')
      positions.push(pos)
  })
  return positions
}

async function openTable(): Promise<{
  editor: Editor
  parsed: Awaited<ReturnType<typeof parseDocx>>
  source: Uint8Array
}> {
  const source = await buildDocx({ bodyXml: TABLE })
  const parsed = await parseDocx(source)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  return { editor, parsed, source }
}

function selectLastCellTextEnd(editor: Editor): void {
  let lastCellTextEnd = 0
  editor.state.doc.descendants((node, pos) => {
    if (node.isText && node.text === 'D') lastCellTextEnd = pos + node.nodeSize
  })
  editor.view.dispatch(
    editor.state.tr.setSelection(TextSelection.create(editor.state.doc, lastCellTextEnd)),
  )
}

function pressKey(editor: Editor, key: string): void {
  const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true })
  editor.view.someProp('handleKeyDown', (handler) => handler(editor.view, event))
}

function clickBelowTrailingTable(editor: Editor): void {
  const event = new MouseEvent('mousedown', { button: 0, bubbles: true, cancelable: true })
  Object.defineProperty(event, 'target', { value: editor.view.dom })
  vi.spyOn(editor.view, 'posAtCoords').mockReturnValue({
    pos: editor.state.doc.content.size,
    inside: -1,
  })
  editor.view.someProp('handleClick', (handler) =>
    handler(editor.view, editor.state.doc.content.size, event),
  )
}

describe('native editable tables', () => {
  it('allows typing after an imported trailing table', async () => {
    const { editor } = await openTable()
    selectLastCellTextEnd(editor)
    vi.spyOn(editor.view, 'endOfTextblock').mockImplementation((dir) => dir === 'down')
    vi.spyOn(editor.view, 'coordsAtPos').mockReturnValue({ left: 0, right: 0, top: 0, bottom: 0 })

    pressKey(editor, 'ArrowDown')

    expect(editor.state.doc.lastChild?.type.name).toBe('docParagraph')
    expect(editor.state.doc.lastChild?.content.size).toBe(0)
    expect(editor.state.selection).toBeInstanceOf(TextSelection)
    expect(editor.state.selection.$from.parent.type.name).toBe('docParagraph')

    editor.commands.insertContent('below')

    expect(editor.state.doc.lastChild?.type.name).toBe('docParagraph')
    expect(editor.state.doc.lastChild?.textContent).toBe('below')
    editor.destroy()
  })

  it('clicking below an imported trailing table places a text cursor in a new paragraph', async () => {
    const { editor } = await openTable()

    clickBelowTrailingTable(editor)

    expect(editor.state.doc.lastChild?.type.name).toBe('docParagraph')
    expect(editor.state.doc.lastChild?.content.size).toBe(0)
    expect(editor.state.selection).toBeInstanceOf(TextSelection)
    expect(editor.state.selection.$from.parent.type.name).toBe('docParagraph')

    editor.commands.insertContent('below-click')

    expect(editor.state.doc.lastChild?.textContent).toBe('below-click')
    editor.destroy()
  })

  it('does not add a second paragraph when clicking below a trailing table with one already', async () => {
    const { editor } = await openTable()
    const pos = editor.state.doc.content.size
    const paragraph = editor.schema.nodes.docParagraph.create()
    const transaction = editor.state.tr.insert(pos, paragraph)
    editor.view.dispatch(transaction.setSelection(TextSelection.create(transaction.doc, pos + 1)))
    const childCount = editor.state.doc.childCount

    clickBelowTrailingTable(editor)

    expect(editor.state.doc.childCount).toBe(childCount)
    expect(editor.state.doc.lastChild?.type.name).toBe('docParagraph')
    editor.destroy()
  })

  it('exiting a trailing table under track changes records no revision', async () => {
    const { editor } = await openTable()
    const storage = editor.storage.trackChanges as TrackChangesStorage
    storage.enabled = true
    storage.author = 'Tester'

    clickBelowTrailingTable(editor)

    expect(editor.state.doc.lastChild?.type.name).toBe('docParagraph')
    expect(collectRevisions(editor.state.doc)).toHaveLength(0)
    editor.destroy()
  })

  it('undoing a trailing-table exit does not recreate its paragraph', async () => {
    const { editor } = await openTable()
    selectLastCellTextEnd(editor)
    vi.spyOn(editor.view, 'endOfTextblock').mockImplementation((dir) => dir === 'down')
    vi.spyOn(editor.view, 'coordsAtPos').mockReturnValue({ left: 0, right: 0, top: 0, bottom: 0 })

    pressKey(editor, 'ArrowDown')
    expect(editor.state.doc.lastChild?.type.name).toBe('docParagraph')

    expect(editor.commands.undo()).toBe(true)

    expect(editor.state.doc.lastChild?.type.name).toBe('docTable')
    expect(editor.state.doc.childCount).toBe(1)
    editor.destroy()
  })

  it('redistributes requested column widths within the section content box', () => {
    expect(fitColumnWidths([200, 200, 200], new Map([[0, 500]]), 600)).toEqual([500, 50, 50])
    const many = fitColumnWidths(new Array(20).fill(100), new Map([[0, 1000]]), 600)
    expect(many.reduce((sum, width) => sum + width, 0)).toBeCloseTo(600, 1)
    expect(many.every((width) => width > 0)).toBe(true)
  })

  it('writes a text mark its attributes in the order the schema declares them', async () => {
    // a table's formatting signature serialises mark attributes in order and compares what
    // the file gave with what the editor holds: another order reads as an edit to every table
    const { editor, parsed } = await openTable()
    const declared = Object.keys(editor.schema.marks.docTextStyle.spec.attrs ?? {})
    const written: string[][] = []
    const visit = (node: PmNode): void => {
      for (const mark of node.marks ?? [])
        if (mark.type === 'docTextStyle') written.push(Object.keys(mark.attrs ?? {}))
      for (const child of node.content ?? []) visit(child)
    }
    visit(blocksToPmDoc(parsed.blocks) as unknown as PmNode)
    expect(written.length).toBeGreaterThan(0)
    for (const keys of written) expect(keys).toEqual(declared.filter((key) => keys.includes(key)))
    editor.destroy()
  })

  it('converts imported tables to schema-native editable nodes', async () => {
    const { editor } = await openTable()
    const json = editor.getJSON() as unknown as PmNode

    expect(json.content?.[0].type).toBe('docTable')
    expect(json.content?.[0].content?.[0].content?.[0]).toMatchObject({
      type: 'docTableCell',
      attrs: { fill: 'D9EAF7', bold: false, color: null, colspan: 1, rowspan: 1 },
    })
    expect(json.content?.[0].content?.[0].content?.[0].content?.[0].content?.[0].marks).toEqual([
      { type: 'bold' },
      {
        type: 'docTextStyle',
        attrs: {
          color: '1F4E78',
          eaSlotEmpty: null,
          sizeHalfPoints: null,
          font: 'Calibri',
          fontAscii: 'Calibri',
          eastAsiaFont: 'Calibri',
          csFont: null,
          csItalic: null,
          charSpacingTwips: null,
          charScaleEm: null,
          charScalePct: null,
          charScaleX: null,
          highlight: null,
          shading: null,
          shadingDisplay: null,
          textOutline: null,
          textEffect: null,
          dstrike: null,
          glow: null,
          textShadow: null,
          textReflection: null,
          textFill: null,
          fxOwn: null,
          positionHalfPoints: null,
          bdr: null,
          bdrOwn: null,
          fitText: null,
          eaLayout: null,
          lang: null,
          metricFace: null,
          noProof: null,
          vertAlign: null,
          em: null,
          otf: null,
          boldOff: null,
          italicOff: null,
          kern: null,
          kernHalfPoints: null,
          caps: null,
          vanish: null,
          vanishOwn: null,
          offGrid: null,
          snapToGridOwn: null,
          eaLang: null,
          cs: null,
          csBold: null,
          rtl: null,
          effRtl: null,
          styleId: null,
          rawRPr:
            '<w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="Calibri"/><w:b/><w:color w:val="1F4E78"/></w:rPr>',
          themeRFonts: null,
          themeColor: null,
          csSize: null,
          tblRun: null,
        },
      },
    ])
    expect(editor.view.dom.querySelector('table.doc-table td')?.textContent).toBe('A')
    expect(editor.view.dom.querySelector('[data-doc-protected="table"]')).toBeNull()
    editor.destroy()
  })

  it('keeps an untouched imported table byte-identical', async () => {
    const { editor, parsed, source } = await openTable()
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)

    expect(plan.changedCount).toBe(0)
    expect(await saveDocx(parsed, plan.saveBlocks)).toEqual(source)
    editor.destroy()
  })

  it('uses the targeted cell-text patch when structure is unchanged', async () => {
    const { editor, parsed } = await openTable()
    const firstCell = cellPositions(editor)[0]
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, firstCell + 2)),
    )
    editor.view.dispatch(editor.state.tr.insertText('Edited '))

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const saved = await saveDocx(parsed, plan.saveBlocks)
    const reparsed = await parseDocx(saved)
    expect(plan.changedCount).toBe(1)
    expect(reparsed.blocks[0].table?.rows[0][0].paras).toEqual(['Edited A'])
    expect(reparsed.blocks[0].originalXml).toContain('<w:tblStyle w:val="TableGrid"/>')
    expect(reparsed.blocks[0].originalXml).toContain('<w:t>B</w:t>')
    editor.destroy()
  })

  it('persists Ribbon-style rich marks by safely regenerating the table', async () => {
    const { editor, parsed } = await openTable()
    const secondCell = cellPositions(editor)[1]
    editor.view.dispatch(
      editor.state.tr.setSelection(CellSelection.create(editor.state.doc, secondCell)),
    )
    editor
      .chain()
      .setMark('bold')
      .setMark('docTextStyle', {
        color: 'FF0000',
        font: 'Arial',
        sizeHalfPoints: 28,
        highlight: null,
        vertAlign: null,
      })
      .run()

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const reparsed = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    const run = reparsed.blocks[0].table?.rows[0][1].richParas?.[0].runs[0]
    expect(plan.changedCount).toBe(1)
    expect(run).toMatchObject({
      text: 'B',
      bold: true,
      color: 'FF0000',
      font: 'Arial',
      sizeHalfPoints: 28,
    })
    expect(reparsed.blocks[0].originalXml).toContain('<w:tblStyle w:val="TableGrid"/>')
    editor.destroy()
  })

  it('round-trips row and column additions through generated OOXML', async () => {
    const { editor, parsed } = await openTable()
    const firstCell = cellPositions(editor)[0]
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, firstCell + 2)),
    )
    expect(addRowAfter(editor.state, editor.view.dispatch)).toBe(true)
    expect(addColumnAfter(editor.state, editor.view.dispatch)).toBe(true)

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const reparsed = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    expect(plan.changedCount).toBe(1)
    expect(reparsed.blocks[0].table?.rows).toHaveLength(3)
    expect(reparsed.blocks[0].table?.rows.every((row) => row.length === 3)).toBe(true)
    expect(reparsed.blocks[0].table?.rows[0][0]).toMatchObject({ fill: 'D9EAF7', bold: true })
    expect(reparsed.blocks[0].table?.rows[0][0].richParas?.[0].runs[0]).toMatchObject({
      text: 'A',
      bold: true,
      color: '1F4E78',
      font: 'Calibri',
    })
    expect(reparsed.blocks[0].originalXml).toContain('<w:tblStyle w:val="TableGrid"/>')
    editor.destroy()
  })

  it('persists a table alignment change (tblAlign → w:jc) through save and reload', async () => {
    const { editor, parsed } = await openTable()
    const table = editor.state.doc.firstChild!
    // the Table Layout ribbon sets tblAlign via updateAttributes('docTable', …)
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(0, undefined, { ...table.attrs, tblAlign: 'center' }),
    )

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(1)
    const reparsed = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    expect(reparsed.blocks[0].table?.align).toBe('center')
    expect(reparsed.blocks[0].originalXml).toContain('<w:jc w:val="center"/>')
    expect(reparsed.blocks[0].originalXml).toContain('<w:tblStyle w:val="TableGrid"/>')
    editor.destroy()
  })

  it('round-trips clamped Ribbon and drag-resized column grids', async () => {
    const { editor, parsed } = await openTable()
    const firstCell = cellPositions(editor)[0]
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, firstCell + 2)),
    )

    expect(setSelectedColumnWidth(900, 624)(editor.state, editor.view.dispatch)).toBe(true)
    expect(constrainSelectedTableWidth(624)(editor.state, editor.view.dispatch)).toBe(true)

    const model = pmTableToModel(editor.getJSON().content![0] as unknown as PmNode)
    expect(model.colWidthsTwips?.reduce((sum, width) => sum + width, 0)).toBeLessThanOrEqual(9360)
    expect(model.colWidthsTwips?.every((width) => width > 0)).toBe(true)

    const plan = pmDocToSavePlan(editor.getJSON() as unknown as PmNode, parsed.blocks)
    const reparsed = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    const savedWidths = reparsed.blocks[0].table?.colWidthsTwips ?? []
    expect(savedWidths.reduce((sum, width) => sum + width, 0)).toBeLessThanOrEqual(9360)
    expect(savedWidths).toHaveLength(2)
    editor.destroy()
  })

  it('renders legacy over-wide grids clamped to the paper edge (content box + right margin)', async () => {
    const { editor } = await openTable()
    const table = editor.state.doc.firstChild!
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(0, undefined, {
        ...table.attrs,
        widthPx: 1200,
        colWidthsPct: [80, 80],
      }),
    )
    // jsdom's style parser drops min(); assert on the toDOM output spec instead
    const spec = editor.schema.nodes.docTable.spec.toDOM!(editor.state.doc.firstChild!) as [
      string,
      Record<string, string>,
      [string, Record<string, string>, ...Array<[string, Record<string, string>]>],
    ]
    expect(spec[1].style).toContain(
      'width:min(1200px,calc(var(--doc-content-w,100%) + var(--doc-margin-right,0px)))',
    )
    const cols = spec[2].slice(2) as Array<[string, Record<string, string>]>
    expect(cols.map((col) => col[1].style)).toEqual(['width:50.00%', 'width:50.00%'])
    editor.destroy()
  })

  it('fixed-layout tables hold the declared width instead of narrowing to the paper', async () => {
    const { editor } = await openTable()
    const table = editor.state.doc.firstChild!
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(0, undefined, {
        ...table.attrs,
        widthPx: 1200,
        tblFixedLayout: true,
      }),
    )
    const spec = editor.schema.nodes.docTable.spec.toDOM!(editor.state.doc.firstChild!) as [
      string,
      Record<string, string>,
    ]
    expect(spec[1].style).toContain('width:1200px')
    expect(spec[1].style).toContain('max-width:none')
    expect(spec[1].style).not.toContain('min(')

    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(0, undefined, {
        ...editor.state.doc.firstChild!.attrs,
        tblAlign: 'center',
      }),
    )
    const centered = editor.schema.nodes.docTable.spec.toDOM!(editor.state.doc.firstChild!) as [
      string,
      Record<string, string>,
    ]
    expect(centered[1].style).toContain('margin-left:calc((var(--doc-content-w,100%) - 1200px)/2)')
    editor.destroy()
  })

  it('resolves a pct table width against its own section column', async () => {
    // w:tblW type="pct" is a share of the section's TEXT COLUMN. The canvas pads by
    // the first section's margins, so a bare 100% made every table of a document
    // with a full-bleed cover section (w:pgMar w:left="0") span the whole paper and
    // hang off its right edge once the section's own left inset is applied.
    const { editor } = await openTable()
    const table = editor.state.doc.firstChild!
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(0, undefined, {
        ...table.attrs,
        tblAutoFit: 'fixed',
        widthPx: null,
        widthPct: 100,
      }),
    )
    const spec = editor.schema.nodes.docTable.spec.toDOM!(editor.state.doc.firstChild!) as [
      string,
      Record<string, string>,
    ]
    expect(spec[1].style).toContain('width:calc(var(--doc-content-w,100%) * 1)')
    expect(spec[1].style).not.toContain('width:100%')
    editor.destroy()
  })

  it('resolves an AutoFit-to-Window table against its own section column', async () => {
    // the imported shape the bug came in on: <w:tblLayout w:type="autofit"/> +
    // <w:tblW w:w="5000" w:type="pct"/> parses as AutoFit to Window
    const pctTable =
      '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/>' +
      '<w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="autofit"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    const source = await buildDocx({ bodyXml: pctTable })
    const parsed = await parseDocx(source)
    expect(parsed.blocks[0].table?.autoFit).toBe('window')
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const spec = editor.schema.nodes.docTable.spec.toDOM!(editor.state.doc.firstChild!) as [
      string,
      Record<string, string>,
    ]
    expect(spec[1].style).toContain('width:var(--doc-content-w,100%)')
    expect(spec[1].style).not.toContain('width:100%')
    editor.destroy()
  })

  it('takes a positive table indent out of the right-margin spill allowance', async () => {
    const { editor } = await openTable()
    const table = editor.state.doc.firstChild!
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(0, undefined, {
        ...table.attrs,
        widthPx: 1200,
        indentTwips: 1450,
      }),
    )
    const spec = editor.schema.nodes.docTable.spec.toDOM!(editor.state.doc.firstChild!) as [
      string,
      Record<string, string>,
    ]
    expect(spec[1].style).toContain(
      'width:min(1200px,calc(var(--doc-content-w,100%) + var(--doc-margin-right,0px) - 96.7px))',
    )
    expect(spec[1].style).toContain('margin-left:96.7px')
    // a negative indent hangs into the left margin and widens the spill by as much
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(0, undefined, {
        ...table.attrs,
        widthPx: 1200,
        indentTwips: -714,
      }),
    )
    const hanging = editor.schema.nodes.docTable.spec.toDOM!(editor.state.doc.firstChild!) as [
      string,
      Record<string, string>,
    ]
    expect(hanging[1].style).toContain(
      'width:min(1200px,calc(var(--doc-content-w,100%) + var(--doc-margin-right,0px) + 47.6px))',
    )
    expect(hanging[1].style).toContain('margin-left:-47.6px')
    editor.destroy()
  })

  it('hangs a start-aligned bidiVisual table from the right margin, indent mirrored', async () => {
    const { editor } = await openTable()
    const table = editor.state.doc.firstChild!
    const specOf = () =>
      editor.schema.nodes.docTable.spec.toDOM!(editor.state.doc.firstChild!) as [
        string,
        Record<string, string>,
      ]
    // prod100 sas 073: fixed layout, 10253 twips wide, w:tblInd -893 — Word puts
    // the right edge 60px past the right margin and lets the table spill left
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(0, undefined, {
        ...table.attrs,
        widthPx: 683,
        tblFixedLayout: true,
        bidiVisual: true,
        indentTwips: -893,
      }),
    )
    let spec = specOf()
    expect(spec[1].dir).toBe('rtl')
    expect(spec[1].style).toContain('width:683px')
    expect(spec[1].style).toContain('margin-left:calc(var(--doc-content-w,100%) - 683px + 59.5px)')

    // autofit grid with a positive indent: the spill allowance is the LEFT margin
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(0, undefined, {
        ...editor.state.doc.firstChild!.attrs,
        tblFixedLayout: false,
        indentTwips: 1450,
      }),
    )
    spec = specOf()
    const width = 'min(683px,calc(var(--doc-content-w,100%) + var(--doc-margin-left,0px) - 96.7px))'
    expect(spec[1].style).toContain(`width:${width}`)
    expect(spec[1].style).toContain(
      `margin-left:calc(var(--doc-content-w,100%) - ${width} - 96.7px)`,
    )

    // explicit right/center alignment keeps the LTR placement rules
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(0, undefined, {
        ...editor.state.doc.firstChild!.attrs,
        tblAlign: 'right',
      }),
    )
    spec = specOf()
    expect(spec[1].style).toContain('margin-left:auto')
    expect(spec[1].style).not.toContain('96.7px')
    editor.destroy()
  })

  it('a floating table (w:tblpPr) drops alignment/indent margins for the float gaps', async () => {
    const { editor } = await openTable()
    const table = editor.state.doc.firstChild!
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(0, undefined, {
        ...table.attrs,
        widthPx: 400,
        tblFloat: 'right',
        tblAlign: 'center',
        indentTwips: 1450,
      }),
    )
    const spec = editor.schema.nodes.docTable.spec.toDOM!(editor.state.doc.firstChild!) as [
      string,
      Record<string, string>,
    ]
    expect(spec[1].class).toContain('doc-table-float-right')
    expect(spec[1].style ?? '').not.toContain('margin-left:')
    expect(spec[1].style ?? '').not.toContain('margin-right:')
    // the indent must not shrink the float width either
    expect(spec[1].style ?? '').not.toContain('96.7px')
    editor.destroy()
  })

  it('clamps a drag-committed grid without any selection inside the table', async () => {
    const { editor } = await openTable()
    // the resize handle sets no selection; a table NodeSelection is not "in table" either
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 0)))
    const cells = cellPositions(editor)
    for (const pos of [cells[0], cells[2]]) {
      const cell = editor.state.doc.nodeAt(pos)!
      editor.view.dispatch(
        editor.state.tr.setNodeMarkup(pos, undefined, { ...cell.attrs, colwidth: [900] }),
      )
    }

    expect(constrainSelectedTableWidth(624)(editor.state, editor.view.dispatch)).toBe(false)
    expect(constrainTableWidthAtCell(cells[0], 624)(editor.state, editor.view.dispatch)).toBe(true)
    const model = pmTableToModel(editor.getJSON().content![0] as unknown as PmNode)
    expect(model.colWidthsTwips!.reduce((sum, width) => sum + width, 0)).toBeLessThanOrEqual(9360)
    expect(model.colWidthsTwips!.every((width) => width > 0)).toBe(true)
    editor.destroy()
  })

  it('constrains after the resize plugin commits, via the activeHandle mouseup path', async () => {
    const { editor } = await openTable()
    editor.view.dom.style.setProperty('--section-content-w', '624px')
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 0)))
    const cells = cellPositions(editor)
    editor.view.dispatch(editor.state.tr.setMeta(columnResizingPluginKey, { setHandle: cells[0] }))
    editor.view.dispatch(
      editor.state.tr.setMeta(columnResizingPluginKey, {
        setDragging: { startX: 0, startWidth: 300 },
      }),
    )
    editor.view.dom.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }))

    // the plugin's window-level finish runs after our handler's microtask checkpoint:
    // replay that ordering, committing an oversized dragged column afterwards
    await Promise.resolve()
    for (const pos of [cells[0], cells[2]]) {
      const cell = editor.state.doc.nodeAt(pos)!
      editor.view.dispatch(
        editor.state.tr.setNodeMarkup(pos, undefined, { ...cell.attrs, colwidth: [900] }),
      )
    }
    editor.view.dispatch(editor.state.tr.setMeta(columnResizingPluginKey, { setDragging: null }))

    await new Promise((resolve) => setTimeout(resolve, 5))
    const model = pmTableToModel(editor.getJSON().content![0] as unknown as PmNode)
    expect(model.colWidthsTwips!.reduce((sum, width) => sum + width, 0)).toBeLessThanOrEqual(9360)
    editor.destroy()
  })

  it('maps merged and split cells between ProseMirror and TableModel', async () => {
    const { editor } = await openTable()
    let positions = cellPositions(editor)
    editor.view.dispatch(
      editor.state.tr.setSelection(
        CellSelection.create(editor.state.doc, positions[0], positions[1]),
      ),
    )
    expect(mergeCells(editor.state, editor.view.dispatch)).toBe(true)

    let table = editor.getJSON().content![0] as PmNode
    let model = pmTableToModel(table)
    expect(model.rows[0][0]).toMatchObject({ colSpan: 2, paras: ['A', 'B'] })

    positions = cellPositions(editor)
    editor.view.dispatch(
      editor.state.tr.setSelection(CellSelection.create(editor.state.doc, positions[0])),
    )
    expect(splitCell(editor.state, editor.view.dispatch)).toBe(true)
    table = editor.getJSON().content![0] as PmNode
    model = pmTableToModel(table)
    expect(model.rows[0]).toHaveLength(2)
    expect(model.rows[0][0].colSpan).toBeUndefined()
    expect(model.rows[0][1].colSpan).toBeUndefined()
    editor.destroy()
  })

  it('deletes a table NodeSelection with Backspace', async () => {
    const { editor } = await openTable()
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 0)))

    expect(editor.commands.keyboardShortcut('Backspace')).toBe(true)
    expect(editor.state.doc.firstChild?.type.name).not.toBe('docTable')
    editor.destroy()
  })

  it('deletes a full CellSelection with forward Delete but preserves partial selections', async () => {
    const partial = await openTable()
    const partialCells = cellPositions(partial.editor)
    partial.editor.view.dispatch(
      partial.editor.state.tr.setSelection(
        CellSelection.create(partial.editor.state.doc, partialCells[0], partialCells[1]),
      ),
    )
    partial.editor.commands.keyboardShortcut('Delete')
    expect(partial.editor.state.doc.firstChild?.type.name).toBe('docTable')
    partial.editor.destroy()

    const whole = await openTable()
    const allCells = cellPositions(whole.editor)
    whole.editor.view.dispatch(
      whole.editor.state.tr.setSelection(
        CellSelection.create(whole.editor.state.doc, allCells[0], allCells.at(-1)!),
      ),
    )
    expect(whole.editor.commands.keyboardShortcut('Delete')).toBe(true)
    expect(whole.editor.state.doc.firstChild?.type.name).not.toBe('docTable')
    whole.editor.destroy()
  })

  it('wraps hRule="exact" row cells in a fixed-height clip box; atLeast rows stay unwrapped', async () => {
    const xml =
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
      '<w:tr><w:trPr><w:trHeight w:val="907" w:hRule="exact"/></w:trPr>' +
      '<w:tc><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr>' +
      '<w:tr><w:trPr><w:trHeight w:val="907" w:hRule="atLeast"/></w:trPr>' +
      '<w:tc><w:p><w:r><w:t>Y</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    const parsed = await parseDocx(await buildDocx({ bodyXml: xml }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const rows = editor.view.dom.querySelectorAll('tr')
    const clip = rows[0].querySelector(':scope > td > div.cell-clip') as HTMLElement
    expect(clip).toBeTruthy()
    expect(clip.style.height).toBe('60.5px')
    expect(rows[1].querySelector('.cell-clip')).toBeNull()
    editor.destroy()
  })

  it('advances declared-height rows by the horizontal gridline width like Word', async () => {
    const bordered =
      '<w:tbl><w:tblPr><w:tblBorders>' +
      '<w:top w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/>' +
      '<w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/>' +
      '</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
      '<w:tr><w:trPr><w:trHeight w:val="814"/></w:trPr>' +
      '<w:tc><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    const parsed = await parseDocx(await buildDocx({ bodyXml: bordered }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const table = editor.view.dom.querySelector('table.doc-table') as HTMLElement
    // sz=4 eighths = 0.5pt gridline = 0.67px at 96dpi
    expect(table.style.getPropertyValue('--doc-row-eat')).toBe('0.67px')
    const tr = table.querySelector('tr') as HTMLElement
    expect(tr.getAttribute('style')).toContain(`calc(54.3px + ${PAD} + var(--doc-row-eat,0px))`)
    editor.destroy()

    const borderless =
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
      '<w:tr><w:trPr><w:trHeight w:val="814"/></w:trPr>' +
      '<w:tc><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    const parsed2 = await parseDocx(await buildDocx({ bodyXml: borderless }))
    const editor2 = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed2.blocks) as never,
    })
    const table2 = editor2.view.dom.querySelector('table.doc-table') as HTMLElement
    expect(table2.style.getPropertyValue('--doc-row-eat')).toBe('')
    editor2.destroy()
  })

  it('advances declared-height rows by explicit tcBorders when the table has no tblBorders', async () => {
    const cell = (borders: string, text: string): string =>
      `<w:tc><w:tcPr><w:tcBorders>${borders}</w:tcBorders></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`
    const lined =
      '<w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/>' +
      '<w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/>'
    const bare =
      '<w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/>'
    const xml =
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
      `<w:tr><w:trPr><w:trHeight w:val="225"/></w:trPr>${cell(bare, 'Title')}</w:tr>` +
      `<w:tr><w:trPr><w:trHeight w:val="225"/></w:trPr>${cell(lined, 'A')}</w:tr>` +
      `<w:tr><w:trPr><w:trHeight w:val="450"/></w:trPr>${cell(lined, 'B')}</w:tr>` +
      '<w:tr><w:trPr><w:trHeight w:val="225"/></w:trPr><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc></w:tr>' +
      '</w:tbl>'
    const parsed = await parseDocx(await buildDocx({ bodyXml: xml }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const table = editor.view.dom.querySelector('table.doc-table') as HTMLElement
    expect(table.style.getPropertyValue('--doc-row-eat')).toBe('')
    const rows = Array.from(table.querySelectorAll('tr')).map((tr) => tr.getAttribute('style'))
    // explicit nil borders: no gridline, no advance; sz=4 = 0.5pt = 0.67px per lined row
    expect(rows[0]).toContain(`calc(15.0px + ${PAD})`)
    expect(rows[1]).toContain(`calc(15.0px + ${PAD} + 0.67px * var(--doc-row-grid,1))`)
    expect(rows[2]).toContain(`calc(30.0px + ${PAD} + 0.67px * var(--doc-row-grid,1))`)
    expect(rows[3]).toContain(`calc(15.0px + ${PAD} + var(--doc-row-eat,0px))`)
    editor.destroy()

    const spec = renderTableSpec({
      rows: [
        [
          {
            paras: ['A'],
            borders: {
              top: { style: 'single', szEighths: 4 },
              bottom: { style: 'single', szEighths: 4 },
            },
          },
        ],
        [{ paras: ['B'], borders: { top: { style: 'nil' }, bottom: { style: 'nil' } } }],
      ],
      rowHeightsTwips: [225, 225],
    })
    const dom = document.createElement('div')
    dom.appendChild(DOMSerializer.renderSpec(document, spec as never).dom)
    const trs = Array.from(dom.querySelectorAll('tr')).map((tr) => tr.getAttribute('style'))
    expect(trs[0]).toContain(`calc(15.0px + ${PAD} + 0.67px * var(--doc-row-grid,1))`)
    expect(trs[1]).toContain(`calc(15.0px + ${PAD})`)
  })

  it('row gridline: mixed cells take the larger of cell line and table gridline, spaced tables none, gap cells ignored', () => {
    const thin = { style: 'single', szEighths: 4 }
    const thick = { style: 'single', szEighths: 12 }
    // one cell explicit thin, one inheriting the table insideH: whichever is wider wins at render time
    expect(rowHeightCss(225, [{ top: thin, bottom: thin }, null])).toBe(
      `height:calc(15.0px + ${PAD} + max(0.67px, var(--doc-row-eat,0px)) * var(--doc-row-grid,1))`,
    )
    expect(rowHeightCss(225, [{ top: thick, bottom: thick }])).toBe(
      `height:calc(15.0px + ${PAD} + 2.00px * var(--doc-row-grid,1))`,
    )
    expect(tableRowEatCss({ insideH: thin } as never, true)).toEqual(['--doc-row-grid:0'])
    expect(tableRowEatCss({ insideH: thin } as never, false)).toEqual(['--doc-row-eat:0.67px'])
    // an all-nil row keeps its bare height even though a gap placeholder (borders null) sits in it
    const nil = { style: 'nil' }
    expect(rowHeightCss(225, [{ top: nil, bottom: nil }])).toBe(`height:calc(15.0px + ${PAD})`)
    // nested tables must not inherit a spaced parent's grid switch or its gridline
    const css = readFileSync(resolve(__dirname, '../src/renderer/styles.css'), 'utf8')
    expect(css).toMatch(/\.doc-table \{[^}]*--doc-row-eat: 0px;[^}]*--doc-row-grid: 1;/s)
  })

  it('adds the cell margins on top of an atLeast trHeight, only the bottom one for hRule=exact (Word probes 2026-09-23 / 2026-10-22)', () => {
    // trHeight 440 twips = 22pt floors the content; tcMar 100 twips (5pt) per side
    // makes the row 33.12pt in Word; an exact row is 27.0 (top margin inside, bottom added)
    const mar = { top: 100, bottom: 100 }
    const noLine = { top: { style: 'nil' }, bottom: { style: 'nil' } }
    expect(rowHeightCss(440, [noLine], [mar])).toBe('height:calc(29.3px + 6.67px + 6.67px)')
    expect(rowHeightCss(440, [noLine], [mar], 'exact')).toBe('height:calc(29.333px + 6.67px)')
    expect(rowHeightCss(440, [noLine], [{ top: 100, bottom: 0 }], 'exact')).toBe(
      'height:calc(29.333px + 0.00px)',
    )
    // exact rows never add the gridline: sz 4/8/24 borders all pitch 74.0pt for trHeight 1480
    const sz24 = {
      top: { style: 'single', szEighths: 24 },
      bottom: { style: 'single', szEighths: 24 },
    }
    expect(rowHeightCss(1480, [sz24], [{ top: 0, bottom: 0 }], 'exact')).toBe(
      'height:calc(98.667px + 0.00px)',
    )
    expect(rowHeightCss(1480, [null], [null], 'exact')).toBe(
      'height:calc(98.667px + var(--doc-cell-pad-b,0px))',
    )
    // a cell with no w:tcMar falls back to the table default
    expect(rowHeightCss(440, [noLine, noLine], [mar, null])).toBe(
      'height:calc(29.3px + max(6.67px, var(--doc-cell-pad-t,0px)) + max(6.67px, var(--doc-cell-pad-b,0px)))',
    )
    // one declared side only: the other falls back
    expect(rowHeightCss(440, [noLine], [{ top: 100 }])).toBe(
      'height:calc(29.3px + 6.67px + var(--doc-cell-pad-b,0px))',
    )
    // the row takes the largest margin per side across its cells (Word probe 2026-10-13)
    expect(rowHeightCss(440, [noLine, noLine], [mar, { top: 240, bottom: 60 }])).toBe(
      'height:calc(29.3px + 16.00px + 6.67px)',
    )
  })

  it('insets cell text by max(margin, border/2) and spans the outer half-borders (Word probe 2026-09-03)', async () => {
    const xml =
      '<w:tbl><w:tblPr><w:tblBorders>' +
      '<w:left w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/>' +
      '<w:insideV w:val="single" w:sz="4"/></w:tblBorders>' +
      '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>' +
      '</w:tblPr><w:tblGrid><w:gridCol w:w="1700"/><w:gridCol w:w="1700"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="1700" w:type="dxa"/>' +
      '<w:tcBorders><w:left w:val="single" w:sz="16"/></w:tcBorders>' +
      '<w:tcMar><w:left w:w="200" w:type="dxa"/></w:tcMar></w:tcPr>' +
      '<w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:tcPr><w:tcW w:w="1700" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>' +
      '</w:tr></w:tbl>'
    const parsed = await parseDocx(await buildDocx({ bodyXml: xml }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const table = editor.view.dom.querySelector('table.doc-table') as HTMLElement
    // 3400-twip grid = 227px (rounded from the total) + half of the collapsed outer lines:
    // the first cell's 2pt (3px) tcBorder wins the left edge, the table's 1px the right
    expect(table.getAttribute('style')).toContain('width: min(229px,')
    expect(table.style.getPropertyValue('--doc-bw-v')).toBe('1px')
    expect(table.style.getPropertyValue('--doc-bw-l')).toBe('1px')
    expect(table.style.getPropertyValue('--doc-cell-pad-l')).toBe('7.2px')
    expect(table.style.getPropertyValue('--doc-cell-pad-t')).toBe('0px')
    const [a, b] = [...table.querySelectorAll('td')] as HTMLElement[]
    // the cell's own 2pt left border and tcMar feed the inset rule as variables, not as padding
    expect(a.style.getPropertyValue('--cell-bw-l')).toBe('3px')
    expect(a.style.getPropertyValue('--doc-cell-pad-l')).toBe('13.333px')
    expect(a.style.paddingLeft).toBe('')
    expect(b.style.getPropertyValue('--cell-bw-l')).toBe('')
    editor.destroy()
  })

  it('hands the border snap delta back to the row height (Word probe 2026-09-04: rows grow by the true sz/8 pt width)', async () => {
    const xml =
      '<w:tbl><w:tblPr><w:tblBorders>' +
      '<w:top w:val="single" w:sz="2"/><w:bottom w:val="single" w:sz="6"/>' +
      '<w:insideH w:val="single" w:sz="4"/></w:tblBorders></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="1700"/><w:gridCol w:w="1700"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="1700" w:type="dxa"/>' +
      '<w:tcBorders><w:bottom w:val="single" w:sz="8"/></w:tcBorders></w:tcPr>' +
      '<w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:tcPr><w:tcW w:w="1700" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>' +
      '</w:tr></w:tbl>'
    const parsed = await parseDocx(await buildDocx({ bodyXml: xml }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const table = editor.view.dom.querySelector('table.doc-table') as HTMLElement
    // drawn 1px each; true widths 0.333 / 1.0 / 0.667px
    expect(table.style.getPropertyValue('--doc-bd-t')).toBe('-0.667px')
    expect(table.style.getPropertyValue('--doc-bd-b')).toBe('0.000px')
    expect(table.style.getPropertyValue('--doc-bd-h')).toBe('-0.333px')
    const [a, b] = [...table.querySelectorAll('td')] as HTMLElement[]
    // a 1pt cell border is drawn 1px but measures 1.333px in Word
    expect(a.style.getPropertyValue('--cell-bd-b')).toBe('0.333px')
    expect(a.style.getPropertyValue('--cell-bd-t')).toBe('')
    expect(b.style.getPropertyValue('--cell-bd-b')).toBe('')
    editor.destroy()
  })

  it('keeps whole-border padding and the bare grid width for spaced (separate-border) tables', async () => {
    const xml =
      '<w:tbl><w:tblPr><w:tblCellSpacing w:w="30" w:type="dxa"/><w:tblBorders>' +
      '<w:left w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/>' +
      '<w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="1700"/><w:gridCol w:w="1700"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="1700" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:tcPr><w:tcW w:w="1700" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>' +
      '</w:tr></w:tbl>'
    const parsed = await parseDocx(await buildDocx({ bodyXml: xml }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const table = editor.view.dom.querySelector('table.doc-table') as HTMLElement
    // 2 x 1700 twips less the 2s gaps (227px) plus the sz 4 borders Word draws outside the boxes
    expect(table.getAttribute('style')).toContain('width: min(231px,')
    expect(table.style.getPropertyValue('--doc-bw-share')).toBe('0')
    expect(table.style.getPropertyValue('--doc-bd-share')).toBe('1')
    editor.destroy()
  })

  it('still wraps an exact row whose top padding consumes the whole height (clip height 0)', async () => {
    const xml =
      '<w:tbl><w:tblPr><w:tblCellMar><w:top w:w="1000" w:type="dxa"/>' +
      '<w:bottom w:w="500" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
      '<w:tr><w:trPr><w:trHeight w:val="907" w:hRule="exact"/></w:trPr>' +
      '<w:tc><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    const parsed = await parseDocx(await buildDocx({ bodyXml: xml }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const clip = editor.view.dom.querySelector('td > div.cell-clip') as HTMLElement
    expect(clip).toBeTruthy()
    expect(clip.style.height).toBe('0px')
    editor.destroy()
  })
})

describe('row-wide vertical cell margins (Word probe 2026-10-13)', () => {
  async function open(xml: string): Promise<Editor> {
    const parsed = await parseDocx(await buildDocx({ bodyXml: xml, withImage: true }))
    return new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
  }
  const tcMar = (top: number, bottom: number) =>
    `<w:tcMar><w:top w:w="${top}" w:type="dxa"/><w:bottom w:w="${bottom}" w:type="dxa"/></w:tcMar>`
  const cellXml = (tcPr: string, body: string) =>
    `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${tcPr}</w:tcPr>${body}</w:tc>`
  const PIC =
    '<w:r><w:drawing><wp:inline><wp:extent cx="247650" cy="247650"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic><pic:blipFill><a:blip r:embed="rId10"/></pic:blipFill></pic:pic>' +
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'

  it('pads every cell with the largest top and bottom margin of its row', async () => {
    const xml =
      '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
      `<w:tr>${cellXml(tcMar(100, 100), '<w:p><w:r><w:t>two</w:t></w:r></w:p>')}` +
      `${cellXml(tcMar(240, 60), '<w:p><w:r><w:t>b</w:t></w:r></w:p>')}</w:tr>` +
      `<w:tr>${cellXml(tcMar(100, 100), '<w:p/>')}${cellXml('', '<w:p/>')}</w:tr>` +
      `<w:tr>${cellXml('', '<w:p/>')}${cellXml('', '<w:p/>')}</w:tr></w:tbl>`
    const editor = await open(xml)
    const [r1, r2, r3] = [...editor.view.dom.querySelectorAll('tr')] as HTMLElement[]
    expect(r1.style.getPropertyValue('--doc-row-pad-t')).toBe('16.00px')
    expect(r1.style.getPropertyValue('--doc-row-pad-b')).toBe('6.67px')
    // a cell without the side counts with the table default
    expect(r2.style.getPropertyValue('--doc-row-pad-t')).toBe(
      'max(6.67px, var(--doc-cell-pad-t,0px))',
    )
    expect(r3.style.getPropertyValue('--doc-row-pad-t')).toBe('')
    for (const td of editor.view.dom.querySelectorAll('td') as NodeListOf<HTMLElement>) {
      expect(td.style.getPropertyValue('--doc-cell-pad-t')).toBe('')
      expect(td.style.getPropertyValue('--doc-cell-pad-b')).toBe('')
    }
    const css = readFileSync(resolve(__dirname, '../src/renderer/styles.css'), 'utf8')
    expect(css).toContain('padding: var(--doc-row-pad-t, var(--doc-cell-pad-t, 0px))')
    // nested tables must not inherit the host row's padding vars
    expect(css).toMatch(
      /\.doc-table \{[^}]*--doc-row-pad-t: initial;[^}]*--doc-row-pad-b: initial;/s,
    )
  })

  it('sizes a picture-only cell paragraph by the picture alone', async () => {
    const xml =
      '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
      `<w:tr>${cellXml(tcMar(40, 40), `<w:p><w:pPr><w:spacing w:line="276" w:lineRule="auto"/></w:pPr>${PIC}</w:p>`)}` +
      `${cellXml(tcMar(40, 40), `<w:p>${PIC}<w:r><w:t>caption</w:t></w:r></w:p>`)}</w:tr></w:tbl>`
    const editor = await open(xml)
    const [picOnly, withText] = [...editor.view.dom.querySelectorAll('td p')] as HTMLElement[]
    expect(picOnly.classList.contains('doc-p-pic')).toBe(true)
    // the auto multiple becomes the .doc-p-pic padding, not a strut
    expect(picOnly.style.lineHeight).toBe('')
    expect(picOnly.style.getPropertyValue('--doc-line-mult')).toBe('1.15')
    expect(withText.classList.contains('doc-p-pic')).toBe(false)
  })
})
