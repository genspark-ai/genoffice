import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'

import {
  applyCellEditsToXlsx,
  assertOnlyTouchedEntriesChanged,
} from '@genoffice/xlsx-gateway/gateway/xlsx-gateway'
import {
  applyStructuralOps,
  shiftCellArea,
  shiftCrossSheetFormulas,
  shiftDefinedNames,
  shiftDrawingAnchors,
  shiftFormulaText,
  shiftOleObjectAnchors,
  shiftTablePart,
  shiftVmlObjectAnchors,
  StructuralShiftError,
  type TableColumnInsertion,
} from '@genoffice/xlsx-gateway/gateway/xlsx-structure'
import { buildStructureFixture } from './fixture-builder'

const SHEET = 'Data'

async function fixtureWorksheet(): Promise<string> {
  const zip = await JSZip.loadAsync(await buildStructureFixture())
  return zip.file('xl/worksheets/sheet1.xml')?.async('text') ?? ''
}

describe('applyStructuralOps rows', () => {
  it('inserting rows renumbers rows, cells, merges, dimension, and scoped ranges', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'insert-rows', index: 1, count: 2 }],
      SHEET,
    )
    expect(xml).toContain('<row r="1" spans="1:4">')
    expect(xml).toContain('<row r="4"><c r="A4"><v>2</v></c><c r="D4">')
    expect(xml).toContain('<row r="12"><c r="A12"><v>10</v></c></row>')
    expect(xml).toContain('<dimension ref="A1:D12"/>')
    expect(xml).toContain('<mergeCell ref="A7:B8"/>')
    expect(xml).toContain('<mergeCell ref="C1:D1"/>')
    expect(xml).toContain('sqref="A1:A12"')
    expect(xml).toContain('sqref="B4:B5"')
  })

  it('shifts formulas: relative, absolute, ranges, and leaves other sheets and strings alone', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'insert-rows', index: 1, count: 2 }],
      SHEET,
    )
    // Range A1:A2 spans the insert point, so its end expands.
    expect(xml).toContain('<f>SUM(A1:A4)</f>')
    // $A$2 shifts (Excel moves absolute references too); Other!B9 and the
    // "A1" string literal stay; whole-column B:B is row-op invariant.
    expect(xml).toContain('<f>$A$4+Other!B9+SUM(B:B)&amp;"A1"</f>')
    // Conditional-formatting rule formulas shift with their ranges.
    expect(xml).toContain('<formula>$A4&gt;5</formula>')
  })

  it('deleting rows removes their cells, shrinks merges, and clamps ranges', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'remove-rows', index: 4, count: 2 }],
      SHEET,
    )
    // Rows 5-6 (0-based 4-5) removed: the A5:B6 merge dies entirely.
    expect(xml).not.toContain('A5:B6')
    expect(xml).toContain('<mergeCells count="1"><mergeCell ref="C1:D1"/></mergeCells>')
    expect(xml).toContain('<row r="8"><c r="A8"><v>10</v></c></row>')
    expect(xml).toContain('sqref="A1:A8"')
  })

  it('aborts when a formula references only deleted cells', async () => {
    expect(() =>
      shiftFormulaText(
        'A5*2',
        SHEET,
        { boundary: 4, delta: -2, deleted: { start: 4, end: 5 } },
        'row',
      ),
    ).toThrow(StructuralShiftError)
  })

  it('clamps a range formula that straddles the deleted rows', () => {
    const shifted = shiftFormulaText(
      'SUM(A1:A10)',
      SHEET,
      { boundary: 4, delta: -2, deleted: { start: 4, end: 5 } },
      'row',
    )
    expect(shifted).toBe('SUM(A1:A8)')
  })
})

describe('applyStructuralOps columns', () => {
  it('inserting a column shifts cell letters, col defs, and drops span hints', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'insert-cols', index: 1, count: 1 }],
      SHEET,
    )
    expect(xml).not.toContain('spans=')
    expect(xml).toContain('<c r="D1"><v>7</v></c>')
    expect(xml).toContain('<c r="E2"><f>SUM(A1:A2)</f>')
    expect(xml).toContain('<col min="3" max="4" width="20" customWidth="1"/>')
    // B4's own cell moves to C4 and its whole-column reference shifts.
    expect(xml).toContain('<c r="C4"><f>$A$2+Other!B9+SUM(C:C)&amp;"A1"</f>')
    expect(xml).toContain('<mergeCell ref="A5:C6"/>')
    expect(xml).toContain('sqref="C2:C3"')
  })

  it('deleting a column removes its cells and shifts the rest left', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'remove-cols', index: 2, count: 1 }],
      SHEET,
    )
    expect(xml).not.toContain('<c r="C1">')
    expect(xml).toContain('<c r="C2"><f>SUM(A1:A2)</f>')
    expect(xml).toContain('<mergeCell ref="A5:B6"/>')
    // C1:D1 merge loses its deleted column and collapses to a single cell.
    expect(xml).toContain('<mergeCell ref="C1:C1"/>')
  })

  it('ops compose in order', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [
        { kind: 'insert-rows', index: 0, count: 1 },
        { kind: 'remove-rows', index: 0, count: 1 },
      ],
      SHEET,
    )
    expect(xml).toContain('<row r="1" spans="1:4"><c r="A1"><v>1</v></c>')
    expect(xml).toContain('<f>SUM(A1:A2)</f>')
  })

  it('infers omitted row and cell addresses before shifting', () => {
    const xml = applyStructuralOps(
      '<worksheet><sheetData><row><c r="A1"><v>1</v></c><c><v>2</v></c></row><row><c r="A2"><v>3</v></c><c><v>4</v></c></row></sheetData></worksheet>',
      [{ kind: 'insert-cols', index: 0, count: 1 }],
      SHEET,
    )
    expect(xml).toContain('<row r="1"><c r="B1"><v>1</v></c><c r="C1"><v>2</v></c></row>')
    expect(xml).toContain('<row r="2"><c r="B2"><v>3</v></c><c r="C2"><v>4</v></c></row>')
  })

  it('infers omitted row addresses before deleting and sizing', () => {
    const removed = applyStructuralOps(
      '<worksheet><sheetData><row><c r="A1"><v>1</v></c></row><row><c r="A2"><v>2</v></c></row></sheetData></worksheet>',
      [{ kind: 'remove-rows', index: 0, count: 1 }],
      SHEET,
    )
    expect(removed).toContain('<row r="1"><c r="A1"><v>2</v></c></row>')
    expect(removed).not.toContain('<v>1</v>')

    const sized = applyStructuralOps(
      '<worksheet><sheetData><row><c r="A1"><v>1</v></c></row></sheetData></worksheet>',
      [{ kind: 'set-row-size', start: 0, end: 0, size: 20 }],
      SHEET,
    )
    expect(sized).toContain('<row r="1" ht="20" customHeight="1"><c r="A1"><v>1</v></c></row>')
  })
})

describe('merge operations', () => {
  it('adds a merge to an existing mergeCells section and updates the count', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'merge-cells', range: { startRow: 7, endRow: 8, startColumn: 0, endColumn: 1 } }],
      SHEET,
    )
    expect(xml).toContain('<mergeCell ref="A8:B9"/></mergeCells>')
    expect(xml).toContain('<mergeCells count="3">')
  })

  it('creates the mergeCells section after sheetData when absent', () => {
    const xml = applyStructuralOps(
      '<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>',
      [{ kind: 'merge-cells', range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 0 } }],
      SHEET,
    )
    expect(xml).toContain('</sheetData><mergeCells count="1"><mergeCell ref="A1:A2"/></mergeCells>')
  })

  it('unmerges by removing the exact range and drops an emptied section', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [
        { kind: 'unmerge-cells', range: { startRow: 4, endRow: 5, startColumn: 0, endColumn: 1 } },
        { kind: 'unmerge-cells', range: { startRow: 0, endRow: 0, startColumn: 2, endColumn: 3 } },
      ],
      SHEET,
    )
    expect(xml).not.toContain('<mergeCells')
  })

  it('a merge recorded before a row insert lands at the shifted position', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [
        { kind: 'merge-cells', range: { startRow: 7, endRow: 7, startColumn: 0, endColumn: 3 } },
        { kind: 'insert-rows', index: 0, count: 1 },
      ],
      SHEET,
    )
    expect(xml).toContain('<mergeCell ref="A9:D9"/>')
  })

  it('unmerges any existing merge intersecting a single cell or wider range', async () => {
    const partial = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'unmerge-cells', range: { startRow: 4, endRow: 4, startColumn: 1, endColumn: 1 } }],
      SHEET,
    )
    expect(partial).not.toContain('A5:B6')
    expect(partial).toContain('<mergeCell ref="C1:D1"/>')
    expect(partial).toContain('<mergeCells count="1">')

    const wide = applyStructuralOps(
      partial,
      [{ kind: 'unmerge-cells', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 3 } }],
      SHEET,
    )
    expect(wide).not.toContain('<mergeCells')
  })

  it('ignores degenerate 1x1 merge-cells and replaces overlapping merges cleanly', async () => {
    const ignored = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'merge-cells', range: { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 } }],
      SHEET,
    )
    expect(ignored).not.toContain('B2:B2')
    expect(ignored).toContain('<mergeCells count="2">')

    const replaced = applyStructuralOps(
      ignored,
      [{ kind: 'merge-cells', range: { startRow: 4, endRow: 5, startColumn: 0, endColumn: 2 } }],
      SHEET,
    )
    expect(replaced).not.toContain('A5:B6')
    expect(replaced).toContain('<mergeCell ref="C1:D1"/>')
    expect(replaced).toContain('<mergeCell ref="A5:C6"/>')
    expect(replaced).toContain('<mergeCells count="2">')
  })
})

describe('cross-sheet reference rewriting', () => {
  const otherSheet =
    '<worksheet><sheetData><row r="9"><c r="B9"><f>SUM(Data!A5:A10)+Data!$A$8+A5</f><v>1</v></c></row></sheetData></worksheet>'

  it('shifts only references qualified to the edited sheet', () => {
    const shifted = shiftCrossSheetFormulas(otherSheet, SHEET, [
      { kind: 'insert-rows', index: 2, count: 2 },
    ])
    // Data!A5:A10 and Data!$A$8 shift; the local A5 does not.
    expect(shifted).toContain('<f>SUM(Data!A7:A12)+Data!$A$10+A5</f>')
  })

  it('matches sheet qualifiers case-insensitively', () => {
    const cased = otherSheet
      .replace('Data!A5:A10', 'data!A5:A10')
      .replace('Data!$A$8', "'dAtA'!$A$8")
    const shifted = shiftCrossSheetFormulas(cased, SHEET, [
      { kind: 'insert-rows', index: 2, count: 2 },
    ])
    expect(shifted).toContain("<f>SUM(data!A7:A12)+'dAtA'!$A$10+A5</f>")
  })

  it('skips self-closing shared formulas and still shifts the formula after them', () => {
    // `<f t="shared" si="0"/>` is not an opening tag: matching it once
    // swallowed everything up to the next `</f>` and re-escaped it (suppliers
    // regression: `<v>` became `&lt;v&gt;`).
    const sharedFormulaSheet =
      '<worksheet><sheetData><row r="5">' +
      '<c r="F5" s="26"><f t="shared" si="0"/><v>0.24</v></c>' +
      '<c r="G5"><f>SUM(Data!A5:A9)</f><v>7</v></c>' +
      '</row></sheetData></worksheet>'
    const shifted = shiftCrossSheetFormulas(sharedFormulaSheet, SHEET, [
      { kind: 'insert-rows', index: 2, count: 1 },
    ])
    expect(shifted).toContain('<f t="shared" si="0"/><v>0.24</v>')
    expect(shifted).toContain('<f>SUM(Data!A6:A10)</f>')
    expect(shifted).not.toContain('&lt;v&gt;')
  })

  it('fails closed when a qualified reference lands in a deleted range', () => {
    expect(() =>
      shiftCrossSheetFormulas(otherSheet, SHEET, [{ kind: 'remove-rows', index: 7, count: 1 }]),
    ).toThrow(StructuralShiftError)
  })

  it('shifts defined names', () => {
    const workbook =
      '<workbook><definedNames><definedName name="x">Data!$A$8</definedName><definedName name="y">Other!$A$8</definedName></definedNames></workbook>'
    const shifted = shiftDefinedNames(workbook, SHEET, [
      { kind: 'insert-rows', index: 2, count: 3 },
    ])
    expect(shifted).toContain('<definedName name="x">Data!$A$11</definedName>')
    expect(shifted).toContain('<definedName name="y">Other!$A$8</definedName>')
  })
})

const DRAWING_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
  '<xdr:twoCellAnchor>' +
  '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>100</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>50</xdr:rowOff></xdr:from>' +
  '<xdr:to><xdr:col>3</xdr:col><xdr:colOff>200</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>60</xdr:rowOff></xdr:to>' +
  '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Shape 2"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>' +
  '<xdr:clientData/>' +
  '</xdr:twoCellAnchor>' +
  '<xdr:oneCellAnchor>' +
  '<xdr:from><xdr:col>2</xdr:col><xdr:colOff>10</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>20</xdr:rowOff></xdr:from>' +
  '<xdr:ext cx="100" cy="100"/>' +
  '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="Pic 3"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill/><xdr:spPr/></xdr:pic>' +
  '<xdr:clientData/>' +
  '</xdr:oneCellAnchor>' +
  '<xdr:absoluteAnchor><xdr:pos x="10" y="10"/><xdr:ext cx="5" cy="5"/><xdr:clientData/></xdr:absoluteAnchor>' +
  '</xdr:wsDr>'

describe('shiftDrawingAnchors', () => {
  it('row insert shifts markers past the boundary; absoluteAnchor stays', () => {
    const xml = shiftDrawingAnchors(DRAWING_XML, [{ kind: 'insert-rows', index: 6, count: 2 }])
    // from row 5 is before the boundary; to row 8 shifts (object grows).
    expect(xml).toContain(
      '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>100</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>50</xdr:rowOff></xdr:from>',
    )
    expect(xml).toContain(
      '<xdr:to><xdr:col>3</xdr:col><xdr:colOff>200</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>60</xdr:rowOff></xdr:to>',
    )
    expect(xml).toContain('<xdr:row>8</xdr:row><xdr:rowOff>20</xdr:rowOff>')
    expect(xml).toContain('<xdr:absoluteAnchor><xdr:pos x="10" y="10"/>')
  })

  it('row delete clamps markers inside the span and zeroes their offsets', () => {
    const xml = shiftDrawingAnchors(DRAWING_XML, [{ kind: 'remove-rows', index: 5, count: 4 }])
    // The whole object (rows 5-8) sat in the deleted span: kept, compressed.
    expect(xml).toContain(
      '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>100</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>',
    )
    expect(xml).toContain(
      '<xdr:to><xdr:col>3</xdr:col><xdr:colOff>200</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>',
    )
    expect(xml).toContain('name="Shape 2"')
    // oneCellAnchor's from clamps too; its ext is untouched.
    expect(xml).toContain(
      '<xdr:col>2</xdr:col><xdr:colOff>10</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff>',
    )
    expect(xml).toContain('<xdr:ext cx="100" cy="100"/>')
  })

  it('rows past a deleted span shift up without clamping', () => {
    const xml = shiftDrawingAnchors(DRAWING_XML, [{ kind: 'remove-rows', index: 0, count: 2 }])
    expect(xml).toContain('<xdr:row>3</xdr:row><xdr:rowOff>50</xdr:rowOff>')
    expect(xml).toContain('<xdr:row>6</xdr:row><xdr:rowOff>60</xdr:rowOff>')
  })

  it('column insert and delete move the col markers', () => {
    const inserted = shiftDrawingAnchors(DRAWING_XML, [{ kind: 'insert-cols', index: 2, count: 1 }])
    expect(inserted).toContain('<xdr:from><xdr:col>1</xdr:col>')
    expect(inserted).toContain('<xdr:to><xdr:col>4</xdr:col>')
    const removed = shiftDrawingAnchors(DRAWING_XML, [{ kind: 'remove-cols', index: 2, count: 2 }])
    // to col 3 was inside the deleted span: clamps to 2, colOff zeroed.
    expect(removed).toContain('<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff>')
  })
})

const OLE_SHEET_XML =
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>' +
  '<legacyDrawing r:id="rId2"/>' +
  '<oleObjects><mc:AlternateContent><mc:Choice Requires="x14"><oleObject progId="Word.Document.12" shapeId="1025" r:id="rId3">' +
  '<objectPr defaultSize="0" r:id="rId4"><anchor moveWithCells="1">' +
  '<from><xdr:col>1</xdr:col><xdr:colOff>10</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>50</xdr:rowOff></from>' +
  '<to><xdr:col>3</xdr:col><xdr:colOff>20</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>60</xdr:rowOff></to>' +
  '</anchor></objectPr></oleObject></mc:Choice>' +
  '<mc:Fallback><oleObject progId="Word.Document.12" shapeId="1025" r:id="rId3"/></mc:Fallback></mc:AlternateContent></oleObjects>' +
  '</worksheet>'

const OLE_VML_XML =
  '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
  '<v:shape id="_x0000_s1025" type="#_x0000_t75"><x:ClientData ObjectType="Pict"><x:Anchor>1, 10, 5, 50, 3, 20, 8, 60</x:Anchor></x:ClientData></v:shape>' +
  '<v:shape id="_x0000_s1026" type="#_x0000_t202"><x:ClientData ObjectType="Note"><x:Anchor>4, 15, 6, 2, 6, 15, 9, 2</x:Anchor><x:Row>5</x:Row><x:Column>3</x:Column></x:ClientData></v:shape>' +
  '</xml>'

describe('applyStructuralOps oleObjects anchors', () => {
  it('row insert shifts the objectPr markers past the boundary like a drawing anchor', () => {
    const xml = applyStructuralOps(
      OLE_SHEET_XML,
      [{ kind: 'insert-rows', index: 6, count: 2 }],
      SHEET,
    )
    expect(xml).toContain(
      '<from><xdr:col>1</xdr:col><xdr:colOff>10</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>50</xdr:rowOff></from>',
    )
    expect(xml).toContain(
      '<to><xdr:col>3</xdr:col><xdr:colOff>20</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>60</xdr:rowOff></to>',
    )
    // The embedding rel, shapeId and fallback element are not touched.
    expect(xml).toContain(
      '<mc:Fallback><oleObject progId="Word.Document.12" shapeId="1025" r:id="rId3"/></mc:Fallback>',
    )
  })

  it('row delete clamps covered markers with zeroed offsets; column ops move col marks', () => {
    const removed = applyStructuralOps(
      OLE_SHEET_XML,
      [{ kind: 'remove-rows', index: 5, count: 4 }],
      SHEET,
    )
    expect(removed).toContain('<xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></from>')
    expect(removed).toContain('<xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></to>')
    const cols = applyStructuralOps(
      OLE_SHEET_XML,
      [{ kind: 'insert-cols', index: 2, count: 1 }],
      SHEET,
    )
    expect(cols).toContain('<from><xdr:col>1</xdr:col>')
    expect(cols).toContain('<to><xdr:col>4</xdr:col>')
  })

  it('a row move carries an object inside the moved block and leaves a straddling one', () => {
    // Rows 5-8 move up before row 2: the object lands on rows 2-5.
    const moved = applyStructuralOps(
      OLE_SHEET_XML,
      [{ kind: 'move-rows', index: 5, count: 4, before: 2 }],
      SHEET,
    )
    expect(moved).toContain('<xdr:row>2</xdr:row><xdr:rowOff>50</xdr:rowOff></from>')
    expect(moved).toContain('<xdr:row>5</xdr:row><xdr:rowOff>60</xdr:rowOff></to>')
    // Moving rows 0-1 below row 3 does not touch an object on rows 5-8
    // (outside both swapped blocks: 0-1 and 2-3).
    expect(
      applyStructuralOps(
        OLE_SHEET_XML,
        [{ kind: 'move-rows', index: 0, count: 2, before: 4 }],
        SHEET,
      ),
    ).toContain('<xdr:row>5</xdr:row><xdr:rowOff>50</xdr:rowOff></from>')
  })

  it('leaves worksheets without oleObjects untouched', async () => {
    const source = await fixtureWorksheet()
    expect(source).not.toContain('<oleObjects')
    expect(shiftOleObjectAnchors(source, [{ kind: 'insert-rows', index: 1, count: 2 }])).toBe(
      source,
    )
  })
})

describe('shiftVmlObjectAnchors', () => {
  it('shifts the Pict shape anchor rows and leaves note shapes alone', () => {
    const xml = shiftVmlObjectAnchors(OLE_VML_XML, [{ kind: 'insert-rows', index: 6, count: 2 }])
    expect(xml).toContain('<x:Anchor>1, 10, 5, 50, 3, 20, 10, 60</x:Anchor>')
    expect(xml).toContain('<x:Anchor>4, 15, 6, 2, 6, 15, 9, 2</x:Anchor><x:Row>5</x:Row>')
  })

  it('clamps deleted rows with a zero pixel offset and moves columns', () => {
    const removed = shiftVmlObjectAnchors(OLE_VML_XML, [
      { kind: 'remove-rows', index: 5, count: 4 },
    ])
    expect(removed).toContain('<x:Anchor>1, 10, 5, 0, 3, 20, 5, 0</x:Anchor>')
    const cols = shiftVmlObjectAnchors(OLE_VML_XML, [{ kind: 'remove-cols', index: 2, count: 2 }])
    expect(cols).toContain('<x:Anchor>1, 10, 5, 50, 2, 0, 8, 60</x:Anchor>')
  })

  it('moves the anchor with a row move and is a no-op without Pict shapes or shifting ops', () => {
    const moved = shiftVmlObjectAnchors(OLE_VML_XML, [
      { kind: 'move-rows', index: 5, count: 4, before: 2 },
    ])
    expect(moved).toContain('<x:Anchor>1, 10, 2, 50, 3, 20, 5, 60</x:Anchor>')
    const notesOnly = OLE_VML_XML.replace(/<v:shape id="_x0000_s1025"[\s\S]*?<\/v:shape>/, '')
    expect(shiftVmlObjectAnchors(notesOnly, [{ kind: 'insert-rows', index: 0, count: 1 }])).toBe(
      notesOnly,
    )
    expect(
      shiftVmlObjectAnchors(OLE_VML_XML, [{ kind: 'set-row-size', start: 0, end: 1, size: 20 }]),
    ).toBe(OLE_VML_XML)
  })
})

const TABLE_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T1" displayName="T1" ref="B2:D5" totalsRowShown="0">' +
  '<autoFilter ref="B2:D5"/>' +
  '<tableColumns count="3"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/><tableColumn id="3" name="c"/></tableColumns>' +
  '<tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/>' +
  '</table>'

describe('shiftTablePart', () => {
  it('shiftCellArea lands where the saved table ref lands', () => {
    const ops = [
      { kind: 'insert-rows', index: 2, count: 3 },
      { kind: 'remove-rows', index: 5, count: 2 },
      { kind: 'insert-cols', index: 2, count: 1 },
      { kind: 'remove-cols', index: 3, count: 2 },
    ] as const
    expect(shiftTablePart(TABLE_XML, ops)).toMatch(/<table [^>]*ref="B2:C6"/)
    expect(shiftCellArea({ startRow: 1, endRow: 4, startColumn: 1, endColumn: 3 }, ops)).toEqual({
      startRow: 1,
      endRow: 5,
      startColumn: 1,
      endColumn: 2,
    })
    expect(
      shiftCellArea({ startRow: 1, endRow: 4, startColumn: 1, endColumn: 3 }, [
        { kind: 'remove-rows', index: 0, count: 10 },
      ]),
    ).toBeNull()
  })

  it('inserting rows inside the table grows ref and autoFilter', () => {
    const xml = shiftTablePart(TABLE_XML, [{ kind: 'insert-rows', index: 2, count: 2 }])
    expect(xml).toContain('ref="B2:D7" totalsRowShown="0"')
    expect(xml).toContain('<autoFilter ref="B2:D7"/>')
  })

  it('inserting rows above shifts the table; below leaves it alone', () => {
    const above = shiftTablePart(TABLE_XML, [{ kind: 'insert-rows', index: 0, count: 1 }])
    expect(above).toContain('ref="B3:D6"')
    expect(above).toContain('<autoFilter ref="B3:D6"/>')
    expect(shiftTablePart(TABLE_XML, [{ kind: 'insert-rows', index: 5, count: 3 }])).toBe(TABLE_XML)
  })

  it('deleting data rows shrinks the table', () => {
    const xml = shiftTablePart(TABLE_XML, [{ kind: 'remove-rows', index: 3, count: 1 }])
    expect(xml).toContain('ref="B2:D4"')
  })

  it('fails closed on header-row deletion, whole-table deletion, and emptying deletions', () => {
    expect(() => shiftTablePart(TABLE_XML, [{ kind: 'remove-rows', index: 1, count: 1 }])).toThrow(
      /header row/,
    )
    expect(() => shiftTablePart(TABLE_XML, [{ kind: 'remove-rows', index: 0, count: 10 }])).toThrow(
      StructuralShiftError,
    )
    expect(() => shiftTablePart(TABLE_XML, [{ kind: 'remove-rows', index: 2, count: 3 }])).toThrow(
      /without data rows/,
    )
  })

  it('fails closed when a totals row would be deleted', () => {
    const withTotals = TABLE_XML.replace('totalsRowShown="0"', 'totalsRowCount="1"')
    expect(() => shiftTablePart(withTotals, [{ kind: 'remove-rows', index: 4, count: 1 }])).toThrow(
      /totals row/,
    )
  })

  it('column shifts outside the table move ref without touching the columns', () => {
    const before = shiftTablePart(TABLE_XML, [{ kind: 'insert-cols', index: 0, count: 2 }])
    expect(before).toContain('ref="D2:F5"')
    expect(before).toContain('<autoFilter ref="D2:F5"/>')
    expect(before).toContain('<tableColumns count="3">')
    const removedLeft = shiftTablePart(TABLE_XML, [{ kind: 'remove-cols', index: 0, count: 1 }])
    expect(removedLeft).toContain('ref="A2:C5"')
    expect(removedLeft).toContain('<tableColumns count="3">')
    expect(shiftTablePart(TABLE_XML, [{ kind: 'insert-cols', index: 4, count: 1 }])).toBe(TABLE_XML)
    // An insert at the table's first column shifts the whole table right.
    const atStart = shiftTablePart(TABLE_XML, [{ kind: 'insert-cols', index: 1, count: 1 }])
    expect(atStart).toContain('ref="C2:E5"')
    expect(atStart).toContain('<tableColumns count="3">')
  })

  it('inserting a column inside the table adds a tableColumn with a fresh id and name', () => {
    const insertions: TableColumnInsertion[] = []
    const xml = shiftTablePart(TABLE_XML, [{ kind: 'insert-cols', index: 2, count: 1 }], insertions)
    expect(xml).toContain('ref="B2:E5"')
    expect(xml).toContain('<autoFilter ref="B2:E5"/>')
    expect(xml).toContain(
      '<tableColumns count="4"><tableColumn id="1" name="a"/><tableColumn id="4" name="Column1"/>' +
        '<tableColumn id="2" name="b"/><tableColumn id="3" name="c"/></tableColumns>',
    )
    expect(insertions).toEqual([{ headerRow: 1, columns: [{ column: 2, id: 4, name: 'Column1' }] }])
  })

  it('generated names skip existing ColumnN entries; multi-count inserts stay ordered', () => {
    const seeded = TABLE_XML.replace('name="a"', 'name="Column1"')
    const xml = shiftTablePart(seeded, [{ kind: 'insert-cols', index: 3, count: 2 }])
    expect(xml).toContain('ref="B2:F5"')
    expect(xml).toContain(
      '<tableColumn id="4" name="Column2"/><tableColumn id="5" name="Column3"/>' +
        '<tableColumn id="3" name="c"/>',
    )
    expect(xml).toContain('<tableColumns count="5">')
  })

  it('deleting a column inside the table removes its tableColumn', () => {
    const xml = shiftTablePart(TABLE_XML, [{ kind: 'remove-cols', index: 2, count: 1 }])
    expect(xml).toContain('ref="B2:C5"')
    expect(xml).toContain(
      '<tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="3" name="c"/></tableColumns>',
    )
  })

  it('a deletion straddling the table edge trims only the covered columns', () => {
    const xml = shiftTablePart(TABLE_XML, [{ kind: 'remove-cols', index: 0, count: 2 }])
    expect(xml).toContain('ref="A2:B5"')
    expect(xml).toContain(
      '<tableColumns count="2"><tableColumn id="2" name="b"/><tableColumn id="3" name="c"/></tableColumns>',
    )
  })

  it('fails closed when a deletion covers every table column', () => {
    expect(() => shiftTablePart(TABLE_XML, [{ kind: 'remove-cols', index: 1, count: 3 }])).toThrow(
      /Deleting all columns of table/,
    )
    expect(() => shiftTablePart(TABLE_XML, [{ kind: 'remove-cols', index: 0, count: 10 }])).toThrow(
      /delete the table first/,
    )
  })

  it('filter criteria and sort conditions follow the reshaped columns', () => {
    const filtered = TABLE_XML.replace(
      '<autoFilter ref="B2:D5"/>',
      '<autoFilter ref="B2:D5">' +
        '<filterColumn colId="1"><filters><filter val="x"/></filters></filterColumn>' +
        '<filterColumn colId="2"><filters><filter val="y"/></filters></filterColumn>' +
        '</autoFilter><sortState ref="B3:D5"><sortCondition ref="C3:C5"/></sortState>',
    )
    const inserted = shiftTablePart(filtered, [{ kind: 'insert-cols', index: 2, count: 1 }])
    expect(inserted).toContain('<filterColumn colId="2"><filters><filter val="x"/>')
    expect(inserted).toContain('<filterColumn colId="3"><filters><filter val="y"/>')
    expect(inserted).toContain('<sortState ref="B3:E5"><sortCondition ref="D3:D5"/></sortState>')
    const removed = shiftTablePart(filtered, [{ kind: 'remove-cols', index: 2, count: 1 }])
    expect(removed).not.toContain('val="x"')
    expect(removed).toContain('<filterColumn colId="1"><filters><filter val="y"/>')
    expect(removed).not.toContain('sortState')
  })

  it('fails closed on merges over the table, allows merges elsewhere', () => {
    expect(() =>
      shiftTablePart(TABLE_XML, [
        { kind: 'merge-cells', range: { startRow: 2, endRow: 2, startColumn: 1, endColumn: 3 } },
      ]),
    ).toThrow(/Merging cells over table/)
    expect(
      shiftTablePart(TABLE_XML, [
        { kind: 'merge-cells', range: { startRow: 8, endRow: 9, startColumn: 0, endColumn: 1 } },
      ]),
    ).toBe(TABLE_XML)
  })

  it('ops compose: an insert above then rows inside use replayed coordinates', () => {
    const xml = shiftTablePart(TABLE_XML, [
      { kind: 'insert-rows', index: 0, count: 1 },
      { kind: 'insert-rows', index: 3, count: 1 },
    ])
    expect(xml).toContain('ref="B3:D7"')
  })
})

describe('calcChain invalidation', () => {
  it('a plain cell edit — formula cell turned into a literal — also drops calcChain', async () => {
    const mutation = await applyCellEditsToXlsx(
      await buildStructureFixture(),
      // D2 is the fixture's formula cell; overwriting it with a number leaves
      // calcChain pointing at a cell that no longer has an <f>
      [{ sheetName: SHEET, row: 1, column: 3, writeValue: true, cell: { value: 4242.5 } }],
      [],
    )
    expect(mutation.removedEntries).toEqual(['xl/calcChain.xml'])
    expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
    const zip = await JSZip.loadAsync(mutation.buffer)
    expect(zip.file('xl/calcChain.xml')).toBeNull()
    expect(await zip.file('[Content_Types].xml')?.async('text')).not.toContain('calcChain')
    expect(await zip.file('xl/_rels/workbook.xml.rels')?.async('text')).not.toContain('calcChain')
  })

  it('the drop is tied to the worksheet rewrite, not to the kind of edit', async () => {
    const mutation = await applyCellEditsToXlsx(
      await buildStructureFixture(),
      // a value edit on a plain (non-formula) cell: no shift, no sheet-set change
      [{ sheetName: SHEET, row: 0, column: 0, writeValue: true, cell: { value: 'plain' } }],
      [],
    )
    expect(mutation.touchedEntries).toContain('xl/worksheets/sheet1.xml')
    expect(mutation.removedEntries).toEqual(['xl/calcChain.xml'])
  })
})

describe('structural save integration', () => {
  it('drops calcChain with its content-type and relationship, then passes preservation', async () => {
    const mutation = await applyCellEditsToXlsx(
      await buildStructureFixture(),
      [
        {
          sheetName: SHEET,
          row: 1,
          column: 0,
          writeValue: true,
          cell: { value: 'inserted row value' },
        },
      ],
      [{ sheetName: SHEET, ops: [{ kind: 'insert-rows', index: 1, count: 1 }] }],
    )
    expect(mutation.removedEntries).toEqual(['xl/calcChain.xml'])
    expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
    const zip = await JSZip.loadAsync(mutation.buffer)
    expect(zip.file('xl/calcChain.xml')).toBeNull()
    const contentTypes = await zip.file('[Content_Types].xml')?.async('text')
    expect(contentTypes).not.toContain('calcChain')
    const rels = await zip.file('xl/_rels/workbook.xml.rels')?.async('text')
    expect(rels).not.toContain('calcChain')
    const worksheet = await zip.file('xl/worksheets/sheet1.xml')?.async('text')
    // The cell edit was journaled at post-insert coordinates: it lands in the
    // newly inserted empty row 2, between the untouched row 1 and shifted row 3.
    expect(worksheet).toContain(
      '<row r="2"><c r="A2" t="inlineStr"><is><t xml:space="preserve">inserted row value</t></is></c></row>',
    )
    expect(worksheet).toContain('<row r="3"><c r="A3"><v>2</v></c><c r="D3"><f>SUM(A1:A3)</f>')
    expect(worksheet).toContain('<row r="11"><c r="A11"><v>10</v></c></row>')
    const workbook = await zip.file('xl/workbook.xml')?.async('text')
    expect(workbook).toContain('fullCalcOnLoad="1"')
  })

  it('drops calcChain on a plain cell edit too — a formula overwritten by a literal invalidates it', async () => {
    const mutation = await applyCellEditsToXlsx(
      await buildStructureFixture(),
      [
        {
          sheetName: SHEET,
          row: 1,
          column: 3, // D2 carries a formula in the fixture's calcChain
          writeValue: true,
          cell: { value: 4242.5 },
        },
      ],
      [],
    )
    expect(mutation.removedEntries).toEqual(['xl/calcChain.xml'])
    expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
    const zip = await JSZip.loadAsync(mutation.buffer)
    expect(zip.file('xl/calcChain.xml')).toBeNull()
    expect(await zip.file('[Content_Types].xml')?.async('text')).not.toContain('calcChain')
    expect(await zip.file('xl/_rels/workbook.xml.rels')?.async('text')).not.toContain('calcChain')
  })

  it('rewrites another sheet referencing the edited one and touches it', async () => {
    const zip = await JSZip.loadAsync(await buildStructureFixture())
    zip.file(
      'xl/worksheets/sheet2.xml',
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>Data!A10</f><v>1</v></c></row></sheetData></worksheet>',
      { createFolders: false },
    )
    const buffer = await zip.generateAsync({ type: 'nodebuffer' })
    const mutation = await applyCellEditsToXlsx(
      buffer,
      [],
      [{ sheetName: SHEET, ops: [{ kind: 'remove-rows', index: 4, count: 2 }] }],
    )
    expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
    expect(mutation.touchedEntries).toContain('xl/worksheets/sheet2.xml')
    const saved = await JSZip.loadAsync(mutation.buffer)
    const other = await saved.file('xl/worksheets/sheet2.xml')?.async('text')
    expect(other).toContain('<f>Data!A8</f>')
  })

  it('still fails closed when a cross-sheet reference is deleted', async () => {
    const zip = await JSZip.loadAsync(await buildStructureFixture())
    zip.file(
      'xl/worksheets/sheet2.xml',
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>Data!A1</f><v>1</v></c></row></sheetData></worksheet>',
      { createFolders: false },
    )
    const buffer = await zip.generateAsync({ type: 'nodebuffer' })
    await expect(
      applyCellEditsToXlsx(
        buffer,
        [],
        [{ sheetName: SHEET, ops: [{ kind: 'remove-rows', index: 0, count: 1 }] }],
      ),
    ).rejects.toThrow('deleted range')
  })

  const anchoredTable =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T1" displayName="T1" ref="A1:B3" totalsRowShown="0">' +
    '<autoFilter ref="A1:B3"/>' +
    '<tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns>' +
    '<tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/>' +
    '</table>'

  const anchoredChart =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
    '<c:chart><c:plotArea><c:barChart><c:ser><c:f>Data!$A$1:$A$10</c:f></c:ser></c:barChart></c:plotArea></c:chart>' +
    '</c:chartSpace>'

  async function buildAnchoredFixture(): Promise<Buffer> {
    const zip = await JSZip.loadAsync(await buildStructureFixture())
    const sheet = (await zip.file('xl/worksheets/sheet1.xml')!.async('text'))
      .replace(
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
      )
      .replace(
        '</worksheet>',
        '<drawing r:id="rIdD"/><tableParts count="1"><tablePart r:id="rIdT"/></tableParts></worksheet>',
      )
    zip.file('xl/worksheets/sheet1.xml', sheet, { createFolders: false })
    zip.file(
      'xl/worksheets/_rels/sheet1.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rIdD" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>' +
        '<Relationship Id="rIdT" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>' +
        '</Relationships>',
      { createFolders: false },
    )
    zip.file('xl/drawings/drawing1.xml', DRAWING_XML, { createFolders: false })
    zip.file('xl/tables/table1.xml', anchoredTable, { createFolders: false })
    zip.file('xl/charts/chart1.xml', anchoredChart, { createFolders: false })
    return zip.generateAsync({ type: 'nodebuffer' })
  }

  it.each([
    { kind: 'insert-cols', index: 5, cell: 'R1', range: 'A1:B3' },
    { kind: 'insert-rows', index: 0, cell: 'Q2', range: 'A2:B4' },
  ] as const)('preserves table column names on $kind', async ({ kind, index, cell, range }) => {
    const zip = await JSZip.loadAsync(await buildAnchoredFixture())
    const sheet = 'xl/worksheets/sheet1.xml'
    const table = 'xl/tables/table1.xml'
    const tableXml = anchoredTable
      .replaceAll('"T1"', '"Sales"')
      .replace('name="a"', 'name="Q1"')
      .replace('name="b"', 'name="Q2"')
    zip.file(table, tableXml)
    const formula = 'SUM(Sales[Q1])+SUM(Sales[[#Data],[Q2]])'
    zip.file(sheet, (await zip.file(sheet)!.async('text')).replace('SUM(A1:A2)', formula + '+Q1'))
    const mutation = await applyCellEditsToXlsx(
      await zip.generateAsync({ type: 'nodebuffer' }),
      [],
      [{ sheetName: SHEET, ops: [{ kind, index, count: 1 }] }],
    )
    assertOnlyTouchedEntriesChanged(mutation)
    const saved = await JSZip.loadAsync(mutation.buffer)
    expect(await saved.file(sheet)!.async('text')).toContain(`<f>${formula}+${cell}</f>`)
    expect(await saved.file(table)!.async('text')).toBe(tableXml.replaceAll('A1:B3', range))
  })

  it('a row insert inside the table shifts table, drawing anchors, and chart refs together', async () => {
    const mutation = await applyCellEditsToXlsx(
      await buildAnchoredFixture(),
      [],
      [{ sheetName: SHEET, ops: [{ kind: 'insert-rows', index: 1, count: 1 }] }],
    )
    expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
    for (const path of [
      'xl/drawings/drawing1.xml',
      'xl/tables/table1.xml',
      'xl/charts/chart1.xml',
    ]) {
      expect(mutation.touchedEntries).toContain(path)
    }
    const zip = await JSZip.loadAsync(mutation.buffer)
    const table = await zip.file('xl/tables/table1.xml')?.async('text')
    expect(table).toContain('ref="A1:B4"')
    expect(table).toContain('<autoFilter ref="A1:B4"/>')
    const drawing = await zip.file('xl/drawings/drawing1.xml')?.async('text')
    expect(drawing).toContain('<xdr:row>6</xdr:row><xdr:rowOff>50</xdr:rowOff>')
    expect(drawing).toContain('<xdr:row>9</xdr:row><xdr:rowOff>60</xdr:rowOff>')
    expect(drawing).toContain('<xdr:row>7</xdr:row><xdr:rowOff>20</xdr:rowOff>')
    const chart = await zip.file('xl/charts/chart1.xml')?.async('text')
    expect(chart).toContain('<c:f>Data!$A$1:$A$11</c:f>')
  })

  it('a row deletion compresses covered drawings, leaves the table above alone, and clamps chart refs', async () => {
    const mutation = await applyCellEditsToXlsx(
      await buildAnchoredFixture(),
      [],
      [{ sheetName: SHEET, ops: [{ kind: 'remove-rows', index: 4, count: 5 }] }],
    )
    expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
    expect(mutation.touchedEntries).not.toContain('xl/tables/table1.xml')
    const zip = await JSZip.loadAsync(mutation.buffer)
    const drawing = await zip.file('xl/drawings/drawing1.xml')?.async('text')
    // The shape sat entirely in the deleted rows: kept, compressed to the start.
    expect(drawing).toContain(
      '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>100</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>',
    )
    expect(drawing).toContain(
      '<xdr:to><xdr:col>3</xdr:col><xdr:colOff>200</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>',
    )
    expect(drawing).toContain('name="Shape 2"')
    const chart = await zip.file('xl/charts/chart1.xml')?.async('text')
    expect(chart).toContain('<c:f>Data!$A$1:$A$5</c:f>')
    const table = await zip.file('xl/tables/table1.xml')?.async('text')
    expect(table).toContain('ref="A1:B3"')
  })

  it('a column insert left of the table shifts its ref and the drawing columns', async () => {
    const mutation = await applyCellEditsToXlsx(
      await buildAnchoredFixture(),
      [],
      [{ sheetName: SHEET, ops: [{ kind: 'insert-cols', index: 0, count: 1 }] }],
    )
    const zip = await JSZip.loadAsync(mutation.buffer)
    const table = await zip.file('xl/tables/table1.xml')?.async('text')
    expect(table).toContain('ref="B1:C3"')
    const drawing = await zip.file('xl/drawings/drawing1.xml')?.async('text')
    expect(drawing).toContain('<xdr:from><xdr:col>2</xdr:col>')
    expect(drawing).toContain('<xdr:to><xdr:col>4</xdr:col>')
  })

  it('a column insert inside the table adopts the header text saved in the same batch', async () => {
    const mutation = await applyCellEditsToXlsx(
      await buildAnchoredFixture(),
      [{ sheetName: SHEET, row: 0, column: 1, writeValue: true, cell: { value: 'Extra' } }],
      [{ sheetName: SHEET, ops: [{ kind: 'insert-cols', index: 1, count: 1 }] }],
    )
    expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
    const zip = await JSZip.loadAsync(mutation.buffer)
    const table = await zip.file('xl/tables/table1.xml')?.async('text')
    expect(table).toContain('ref="A1:C3"')
    expect(table).toContain('<autoFilter ref="A1:C3"/>')
    expect(table).toContain(
      '<tableColumns count="3"><tableColumn id="1" name="a"/><tableColumn id="3" name="Extra"/>' +
        '<tableColumn id="2" name="b"/></tableColumns>',
    )
  })

  it('a column insert inside the table writes the generated name into an empty header cell', async () => {
    const mutation = await applyCellEditsToXlsx(
      await buildAnchoredFixture(),
      [],
      [{ sheetName: SHEET, ops: [{ kind: 'insert-cols', index: 1, count: 1 }] }],
    )
    const zip = await JSZip.loadAsync(mutation.buffer)
    const table = await zip.file('xl/tables/table1.xml')?.async('text')
    expect(table).toContain('<tableColumn id="3" name="Column1"/>')
    const sheet = await zip.file('xl/worksheets/sheet1.xml')?.async('text')
    expect(sheet).toContain(
      '<c r="B1" t="inlineStr"><is><t xml:space="preserve">Column1</t></is></c>',
    )
    // The spliced header cell must keep the row's column order (the fixture
    // row holds A1 and the shifted D1).
    expect(sheet!.indexOf('r="B1"')).toBeGreaterThan(sheet!.indexOf('r="A1"'))
    expect(sheet!.indexOf('r="B1"')).toBeLessThan(sheet!.indexOf('r="D1"'))
  })

  it('a duplicate header gets an Excel-style suffix in both the part and the cell', async () => {
    const mutation = await applyCellEditsToXlsx(
      await buildAnchoredFixture(),
      [{ sheetName: SHEET, row: 0, column: 1, writeValue: true, cell: { value: 'a' } }],
      [{ sheetName: SHEET, ops: [{ kind: 'insert-cols', index: 1, count: 1 }] }],
    )
    const zip = await JSZip.loadAsync(mutation.buffer)
    const table = await zip.file('xl/tables/table1.xml')?.async('text')
    expect(table).toContain('<tableColumn id="3" name="a2"/>')
    const sheet = await zip.file('xl/worksheets/sheet1.xml')?.async('text')
    expect(sheet).toContain('<t xml:space="preserve">a2</t>')
  })

  it('still fails closed when a deletion would hit the table header row', async () => {
    await expect(
      applyCellEditsToXlsx(
        await buildAnchoredFixture(),
        [],
        [{ sheetName: SHEET, ops: [{ kind: 'remove-rows', index: 0, count: 1 }] }],
      ),
    ).rejects.toThrow('header row')
  })

  it('shifts fine when the rels put Target before Id (openpyxl attribute order)', async () => {
    const zip = await JSZip.loadAsync(await buildAnchoredFixture())
    zip.file(
      'xl/worksheets/_rels/sheet1.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Target="../drawings/drawing1.xml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Id="rIdD"/>' +
        '<Relationship Target="../tables/table1.xml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Id="rIdT"/>' +
        '</Relationships>',
      { createFolders: false },
    )
    const mutation = await applyCellEditsToXlsx(
      await zip.generateAsync({ type: 'nodebuffer' }),
      [],
      [{ sheetName: SHEET, ops: [{ kind: 'insert-rows', index: 1, count: 1 }] }],
    )
    expect(mutation.touchedEntries).toContain('xl/drawings/drawing1.xml')
    expect(mutation.touchedEntries).toContain('xl/tables/table1.xml')
    const out = await JSZip.loadAsync(mutation.buffer)
    expect(await out.file('xl/tables/table1.xml')?.async('text')).toContain('ref="A1:B4"')
  })

  it('fails closed when the referenced relationship is genuinely missing', async () => {
    const zip = await JSZip.loadAsync(await buildAnchoredFixture())
    zip.file(
      'xl/worksheets/_rels/sheet1.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rIdT" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>' +
        '</Relationships>',
      { createFolders: false },
    )
    await expect(
      applyCellEditsToXlsx(
        await zip.generateAsync({ type: 'nodebuffer' }),
        [],
        [{ sheetName: SHEET, ops: [{ kind: 'insert-rows', index: 1, count: 1 }] }],
      ),
    ).rejects.toThrow('relationship is missing')
  })

  it('fails closed with a distinct message when the rels part itself is missing', async () => {
    const zip = await JSZip.loadAsync(await buildAnchoredFixture())
    zip.remove('xl/worksheets/_rels/sheet1.xml.rels')
    await expect(
      applyCellEditsToXlsx(
        await zip.generateAsync({ type: 'nodebuffer' }),
        [],
        [{ sheetName: SHEET, ops: [{ kind: 'insert-rows', index: 1, count: 1 }] }],
      ),
    ).rejects.toThrow('sheet1.xml.rels is missing')
  })
})

describe('axis attribute operations', () => {
  it('sets row heights on existing rows and creates missing rows in order', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'set-row-size', start: 1, end: 2, size: 24.75 }],
      SHEET,
    )
    expect(xml).toContain('<row r="2" ht="24.75" customHeight="1">')
    // Row 3 has no element in the fixture; it is created between rows 2 and 4.
    expect(xml).toMatch(/<row r="3" ht="24.75" customHeight="1"\/>\s*<row r="4">/)
    expect(xml).toContain('<row r="1" spans="1:4">')
  })

  it('updates a row that has customHeight without ht without mangling the attribute', () => {
    // WPS-exported sheets often contain rows carrying only customHeight="1".
    // This must not turn `customHeight` into the bare attribute `customHeig`.
    const xml =
      '<worksheet><sheetData><row r="1" customHeight="1" spans="1:4"><c r="A1"><v>1</v></c></row></sheetData></worksheet>'
    const resized = applyStructuralOps(
      xml,
      [{ kind: 'set-row-size', start: 0, end: 0, size: 30 }],
      SHEET,
    )
    expect(resized).toContain(
      '<row r="1" spans="1:4" ht="30" customHeight="1"><c r="A1"><v>1</v></c></row>',
    )
    expect(resized).not.toContain('customHeig ')

    const fitted = applyStructuralOps(
      xml,
      [{ kind: 'set-row-size', start: 0, end: 0, size: 20.25, fitted: true }],
      SHEET,
    )
    expect(fitted).toContain('<row r="1" spans="1:4" ht="20.25"><c r="A1"><v>1</v></c></row>')
    expect(fitted).not.toContain('customHeight')
  })

  it('stores a fitted row height without customHeight, as Excel does', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'set-row-size', start: 1, end: 2, size: 20.25, fitted: true }],
      SHEET,
    )
    expect(xml).toContain('<row r="2" ht="20.25">')
    expect(xml).toMatch(/<row r="3" ht="20.25"\/>\s*<row r="4">/)
    expect(xml).not.toContain('customHeight')
  })

  it('resets row heights by dropping ht/customHeight without creating rows', async () => {
    const withHeights = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'set-row-size', start: 1, end: 2, size: 30 }],
      SHEET,
    )
    const xml = applyStructuralOps(
      withHeights,
      [{ kind: 'set-row-size', start: 1, end: 5, size: null }],
      SHEET,
    )
    expect(xml).not.toContain('ht="30"')
    expect(xml).not.toContain('customHeight')
    expect(xml).not.toContain('<row r="5"')
    expect(xml).toContain('<row r="2"><c r="A2">')
  })

  it('hides and unhides rows declaratively', async () => {
    const hidden = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'set-rows-hidden', start: 1, end: 3, hidden: true }],
      SHEET,
    )
    expect(hidden).toContain('<row r="2" hidden="1">')
    expect(hidden).toMatch(/<row r="3" hidden="1"\/>/)
    const unhidden = applyStructuralOps(
      hidden,
      [{ kind: 'set-rows-hidden', start: 1, end: 3, hidden: false }],
      SHEET,
    )
    expect(unhidden).not.toContain('hidden="1"')
  })

  it('splits an existing col range for a width change and keeps the rest verbatim', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'set-col-size', start: 2, end: 4, size: 12.5 }],
      SHEET,
    )
    // Original col covered B:C (min=2,max=3): B keeps width 20, C joins the new range.
    expect(xml).toContain('<col min="2" max="2" width="20" customWidth="1"/>')
    expect(xml).toContain('<col min="3" max="3" width="12.5" customWidth="1"/>')
    expect(xml).toContain('<col min="4" max="5" width="12.5" customWidth="1"/>')
  })

  it('creates the cols section before sheetData when absent and drops it when emptied', async () => {
    const bare = (await fixtureWorksheet()).replace(/<cols>[\s\S]*?<\/cols>/, '')
    const withWidth = applyStructuralOps(
      bare,
      [{ kind: 'set-col-size', start: 0, end: 0, size: 9 }],
      SHEET,
    )
    expect(withWidth).toMatch(
      /<cols><col min="1" max="1" width="9" customWidth="1"\/><\/cols>\s*<sheetData>/,
    )
    const reset = applyStructuralOps(
      withWidth,
      [{ kind: 'set-col-size', start: 0, end: 0, size: null }],
      SHEET,
    )
    expect(reset).not.toContain('<cols>')
  })

  it('hides columns while preserving unrelated col attributes', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'set-cols-hidden', start: 1, end: 2, hidden: true }],
      SHEET,
    )
    expect(xml).toContain('<col min="2" max="3" width="20" customWidth="1" hidden="1"/>')
  })

  it('applies in order with row inserts: a later height op uses post-insert coordinates', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [
        { kind: 'insert-rows', index: 0, count: 1 },
        { kind: 'set-row-size', start: 0, end: 0, size: 40 },
      ],
      SHEET,
    )
    // The height lands on the inserted screen row 1, not the shifted old row 1.
    expect(xml).toMatch(/<row r="1" ht="40" customHeight="1"\/>/)
    expect(xml).toContain('<row r="2" spans="1:4">')
  })

  it('sizing and visibility ops are allowed on sheets with tables or drawings', () => {
    const guarded =
      '<worksheet><sheetData><row r="1"/></sheetData><tableParts count="1"><tablePart r:id="rId2"/></tableParts><drawing r:id="rId3"/></worksheet>'
    const xml = applyStructuralOps(
      guarded,
      [{ kind: 'set-row-size', start: 0, end: 0, size: 20 }],
      SHEET,
    )
    expect(xml).toContain('<row r="1" ht="20" customHeight="1"/>')
  })
})

describe('outline operations', () => {
  it('sets row outline levels, creates missing rows, and syncs sheetFormatPr', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'set-rows-outline', start: 1, end: 2, level: 2 }],
      SHEET,
    )
    expect(xml).toContain('<row r="2" outlineLevel="2">')
    expect(xml).toMatch(/<row r="3" outlineLevel="2"\/>\s*<row r="4">/)
    expect(xml).toMatch(/<sheetFormatPr[^>]* outlineLevelRow="2"/)
  })

  it('removes the attribute at level 0 and clears the sheetFormatPr maximum', async () => {
    const grouped = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'set-rows-outline', start: 1, end: 2, level: 1 }],
      SHEET,
    )
    const ungrouped = applyStructuralOps(
      grouped,
      [{ kind: 'set-rows-outline', start: 1, end: 2, level: 0 }],
      SHEET,
    )
    expect(ungrouped).not.toContain('outlineLevel')
    expect(ungrouped).not.toContain('outlineLevelRow')
    // A level-0 reset applied directly never creates missing rows.
    const reset = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'set-rows-outline', start: 1, end: 2, level: 0 }],
      SHEET,
    )
    expect(reset).not.toContain('<row r="3"')
  })

  it('writes the collapsed flag only when the op carries one', async () => {
    const collapsed = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'set-rows-outline', start: 3, end: 3, level: 0, collapsed: true }],
      SHEET,
    )
    expect(collapsed).toContain('<row r="4" collapsed="1">')
    const levelOnly = applyStructuralOps(
      collapsed,
      [{ kind: 'set-rows-outline', start: 3, end: 3, level: 1 }],
      SHEET,
    )
    // A level-only op leaves the file's collapsed flag untouched.
    expect(levelOnly).toContain('collapsed="1"')
    expect(levelOnly).toContain('outlineLevel="1"')
  })

  it('sets column outline levels preserving unrelated col attributes', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'set-cols-outline', start: 1, end: 2, level: 1 }],
      SHEET,
    )
    expect(xml).toContain('<col min="2" max="3" width="20" customWidth="1" outlineLevel="1"/>')
    expect(xml).toMatch(/<sheetFormatPr[^>]* outlineLevelCol="1"/)
  })

  it('creates a sheetFormatPr when the worksheet has none', () => {
    const bare = '<worksheet><sheetData><row r="1"/></sheetData></worksheet>'
    const xml = applyStructuralOps(
      bare,
      [{ kind: 'set-rows-outline', start: 0, end: 0, level: 1 }],
      SHEET,
    )
    expect(xml).toMatch(/<sheetFormatPr defaultRowHeight="15" outlineLevelRow="1"\/>\s*<sheetData>/)
  })

  it('outline ops are allowed on sheets with tables or drawings', () => {
    const guarded =
      '<worksheet><sheetData><row r="1"/></sheetData><tableParts count="1"><tablePart r:id="rId2"/></tableParts><drawing r:id="rId3"/></worksheet>'
    const xml = applyStructuralOps(
      guarded,
      [{ kind: 'set-rows-outline', start: 0, end: 0, level: 1 }],
      SHEET,
    )
    expect(xml).toContain('<row r="1" outlineLevel="1"/>')
  })
})

describe('applyStructuralOps row moves', () => {
  const move = (index: number, count: number, before: number) =>
    ({ kind: 'move-rows', index, count, before }) as const

  it('relocates a row with its height/hidden attributes and keeps sheetData ascending', () => {
    const xml =
      '<worksheet><sheetData>' +
      '<row r="1"><c r="A1"><v>1</v></c></row>' +
      '<row r="2" ht="30" customHeight="1" hidden="1"><c r="A2"><v>2</v></c></row>' +
      '<row r="3"><c r="A3"><v>3</v></c></row>' +
      '</sheetData></worksheet>'
    const moved = applyStructuralOps(xml, [move(1, 1, 3)], SHEET)
    expect(moved).toBe(
      '<worksheet><sheetData>' +
        '<row r="1"><c r="A1"><v>1</v></c></row>' +
        '<row r="2"><c r="A2"><v>3</v></c></row>' +
        '<row r="3" ht="30" customHeight="1" hidden="1"><c r="A3"><v>2</v></c></row>' +
        '</sheetData></worksheet>',
    )
  })

  it('moves a block upward and renumbers the displaced rows', () => {
    const xml =
      '<worksheet><sheetData>' +
      '<row r="1"><c r="A1"><v>1</v></c></row>' +
      '<row r="2"><c r="A2"><v>2</v></c></row>' +
      '<row r="3"><c r="A3"><v>3</v></c></row>' +
      '</sheetData></worksheet>'
    const moved = applyStructuralOps(xml, [move(2, 1, 0)], SHEET)
    expect(moved).toBe(
      '<worksheet><sheetData>' +
        '<row r="1"><c r="A1"><v>3</v></c></row>' +
        '<row r="2"><c r="A2"><v>1</v></c></row>' +
        '<row r="3"><c r="A3"><v>2</v></c></row>' +
        '</sheetData></worksheet>',
    )
  })

  it('remaps references into the moved rows and leaves spanning references alone', () => {
    const xml =
      '<worksheet><sheetData>' +
      '<row r="1"><c r="A1"><f>A2+SUM(A1:A3)+SUM(B:B)</f></c></row>' +
      '<row r="2"><c r="A2"><v>2</v></c></row>' +
      '<row r="3"><c r="A3"><v>3</v></c></row>' +
      '</sheetData></worksheet>'
    const moved = applyStructuralOps(xml, [move(1, 1, 3)], SHEET)
    expect(moved).toContain('<f>A3+SUM(A1:A3)+SUM(B:B)</f>')
  })

  it('fails closed when a formula range is torn by the move', () => {
    const xml =
      '<worksheet><sheetData>' +
      '<row r="1"><c r="A1"><f>SUM(A2:A4)</f></c></row>' +
      '<row r="2"><c r="A2"><v>2</v></c></row>' +
      '<row r="3"><c r="A3"><v>3</v></c></row>' +
      '<row r="4"><c r="A4"><v>4</v></c></row>' +
      '<row r="5"><c r="A5"><v>5</v></c></row>' +
      '</sheetData></worksheet>'
    expect(() => applyStructuralOps(xml, [move(3, 2, 1)], SHEET)).toThrow(StructuralShiftError)
  })

  it('moves merges inside the block, keeps spanning merges, tears fail closed', () => {
    const xml =
      '<worksheet><sheetData>' +
      '<row r="1"/><row r="2"/><row r="3"/><row r="4"/>' +
      '</sheetData>' +
      '<mergeCells count="2"><mergeCell ref="A2:B2"/><mergeCell ref="C1:C4"/></mergeCells>' +
      '</worksheet>'
    const moved = applyStructuralOps(xml, [move(1, 1, 4)], SHEET)
    expect(moved).toContain('<mergeCell ref="A4:B4"/>')
    expect(moved).toContain('<mergeCell ref="C1:C4"/>')
    const torn =
      '<worksheet><sheetData><row r="1"/><row r="2"/><row r="3"/><row r="4"/></sheetData>' +
      '<mergeCells count="1"><mergeCell ref="A2:B3"/></mergeCells></worksheet>'
    expect(() => applyStructuralOps(torn, [move(2, 2, 1)], SHEET)).toThrow(StructuralShiftError)
  })

  it('fails closed when a shared formula anchor overlaps the moved rows', () => {
    const xml =
      '<worksheet><sheetData>' +
      '<row r="1"><c r="A1"><f t="shared" ref="A1:A4" si="0">B1*2</f></c></row>' +
      '<row r="2"><c r="A2"><f t="shared" si="0"/></c></row>' +
      '<row r="3"><c r="A3"><f t="shared" si="0"/></c></row>' +
      '<row r="4"><c r="A4"><f t="shared" si="0"/></c></row>' +
      '</sheetData></worksheet>'
    expect(() => applyStructuralOps(xml, [move(1, 1, 4)], SHEET)).toThrow(/shared formula anchor/)
  })

  it('rejects a move whose target sits inside the moved block', () => {
    expect(() =>
      applyStructuralOps('<worksheet><sheetData/></worksheet>', [move(2, 3, 4)], SHEET),
    ).toThrow(StructuralShiftError)
  })

  it('rewrites cross-sheet references and defined names through the swap', () => {
    const other =
      '<worksheet><sheetData><row r="1"><c r="A1"><f>Data!A2</f></c></row></sheetData></worksheet>'
    expect(shiftCrossSheetFormulas(other, SHEET, [move(1, 1, 4)])).toContain('<f>Data!A4</f>')
    const names =
      '<workbook><definedNames><definedName name="x">Data!$A$2</definedName></definedNames></workbook>'
    expect(shiftDefinedNames(names, SHEET, [move(1, 1, 4)])).toContain('Data!$A$4')
  })

  it('moves drawing anchors as pairs and fails closed on straddles', () => {
    const drawing =
      '<xdr:wsDr><xdr:twoCellAnchor>' +
      '<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>5</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>7</xdr:rowOff></xdr:to>' +
      '</xdr:twoCellAnchor></xdr:wsDr>'
    const moved = shiftDrawingAnchors(drawing, [move(2, 2, 1)])
    expect(moved).toContain('<xdr:row>1</xdr:row>')
    expect(moved).toContain('<xdr:row>2</xdr:row>')
    expect(moved).toContain('<xdr:rowOff>5</xdr:rowOff>')
    expect(() => shiftDrawingAnchors(drawing, [move(3, 2, 1)])).toThrow(StructuralShiftError)
  })

  it('relocates a whole table inside the block and rejects header moves', () => {
    const table =
      '<table name="T1" ref="A2:B4" headerRowCount="1" totalsRowCount="0">' +
      '<autoFilter ref="A2:B4"/></table>'
    const relocated = shiftTablePart(table, [move(1, 3, 6)])
    expect(relocated).toContain('ref="A4:B6"')
    expect(() => shiftTablePart(table, [move(1, 2, 5)])).toThrow(/header row/)
  })
})

describe('applyStructuralOps set-col-style (r124)', () => {
  // Excel persists select-all / full-column formatting as the columns'
  // default format — the resolver stands in for StylesheetEditor.resolveStyle.
  const resolver = (base: number, delta: import('../src/shared/desktop-api').WorkbookStyleEdit) =>
    base * 100 + (delta.fontFamily === 'Calibri' ? 7 : 9)

  it('sets style on the span, resolving against each existing col base', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [{ kind: 'set-col-style', start: 0, end: 25, style: { fontFamily: 'Calibri' } }],
      SHEET,
      resolver,
    )
    // uncovered columns get a style-only col resolved from base 0
    expect(xml).toContain('<col min="1" max="1" style="7"/>')
    // the existing width col keeps its width and gains the resolved style
    expect(xml).toMatch(
      /<col min="2" max="3"[^>]*width="20"[^>]*style="7"|<col min="2" max="3"[^>]*style="7"[^>]*width="20"/,
    )
  })

  it('later ops resolve against the style set by earlier ones', async () => {
    const xml = applyStructuralOps(
      await fixtureWorksheet(),
      [
        { kind: 'set-col-style', start: 0, end: 0, style: { fontFamily: 'Calibri' } },
        { kind: 'set-col-style', start: 0, end: 0, style: { fontFamily: 'Georgia' } },
      ],
      SHEET,
      resolver,
    )
    // base 7 (first op) * 100 + 9 (Georgia)
    expect(xml).toContain('<col min="1" max="1" style="709"/>')
  })

  it('drops the op when no resolver is supplied', async () => {
    const before = await fixtureWorksheet()
    const xml = applyStructuralOps(
      before,
      [{ kind: 'set-col-style', start: 0, end: 3, style: { fontFamily: 'Calibri' } }],
      SHEET,
    )
    expect(xml).toBe(before)
  })
})
