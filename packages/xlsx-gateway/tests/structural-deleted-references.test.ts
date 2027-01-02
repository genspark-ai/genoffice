import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'

import { applyCellEditsToXlsx, assertOnlyTouchedEntriesChanged } from '../src/gateway/xlsx-gateway'
import {
  applyStructuralOps,
  shiftChartReferences,
  shiftCrossSheetFormulas,
  shiftDefinedNames,
  StructuralShiftError,
  type StructuralOp,
} from '../src/gateway/xlsx-structure'

const SHEET = 'Data'

const removeRows = (row: number, count = 1): StructuralOp[] => [
  { kind: 'remove-rows', index: row - 1, count },
]
const removeColumn = (index: number): StructuralOp[] => [{ kind: 'remove-cols', index, count: 1 }]

const format = (sqref: string, formula: string): string =>
  `<conditionalFormatting sqref="${sqref}"><cfRule type="expression" priority="1">` +
  `<formula>${formula}</formula></cfRule></conditionalFormatting>`
const validation = (sqref: string, type: string, formula: string): string =>
  `<dataValidations count="1"><dataValidation type="${type}" sqref="${sqref}">` +
  `<formula1>${formula}</formula1></dataValidation></dataValidations>`

function replay(rules: string, ops: readonly StructuralOp[]): string {
  const xml = `<worksheet><sheetData><row r="1"/></sheetData>${rules}</worksheet>`
  return applyStructuralOps(xml, ops, SHEET).replace(/^.*<\/sheetData>|<\/worksheet>$/g, '')
}

describe('rules whose first cell is deleted', () => {
  it.each([
    ['the first row of a table', 'A2:C20', '$B2&gt;5', removeRows(2), 'A2:C19', '$B2&gt;5'],
    ['rows from above the table on', 'A5:C20', '$B5&gt;5', removeRows(3, 4), 'A3:C16', '$B3&gt;5'],
    ['the first column', 'B2:D20', 'B2&gt;$F2', removeColumn(1), 'B2:C20', 'B2&gt;$E2'],
    ['the first range', 'A2:A5 C2:C9', 'A2&gt;5', removeRows(2, 4), 'C2:C5', 'C2&gt;5'],
    ['the top left range', 'C9:C12 A2:A5', 'A2&gt;5', removeRows(2, 4), 'C5:C8', 'C5&gt;5'],
    ['a whole column', 'A:A', 'A1&gt;$B1', removeRows(1), 'A:A', 'A1&gt;$B1'],
    ['the first of whole columns', 'A:C', 'A1&gt;$E1', removeColumn(0), 'A:B', 'A1&gt;$D1'],
    ['one of whole columns', 'A:C', 'A1&gt;$E1', removeColumn(1), 'A:B', 'A1&gt;$D1'],
    ['the first of whole rows', '2:20', 'A2&gt;5', removeRows(2), '2:19', 'A2&gt;5'],
    ['one of whole columns with $', '$A:$C', 'A1&gt;$E1', removeColumn(1), 'A:B', 'A1&gt;$D1'],
    [
      'the first row of a moving average',
      'B5:B20',
      'B5&gt;AVERAGE(B2:B4)',
      removeRows(5),
      'B5:B19',
      'B5&gt;AVERAGE(B2:B4)',
    ],
    [
      'the header, which the first row compares with',
      'A2:A20',
      '$A2&lt;&gt;$A1',
      removeRows(1),
      'A1:A19',
      '$A1&lt;&gt;$A1048576',
    ],
    // Two of the three cells would have to test cells that they never referred to.
    ['two of three tested cells', 'A2:A4', 'A10&gt;0', removeRows(10, 2), 'A2:A4', '#REF!&gt;0'],
    ['one of two tested cells', 'A2:A3', 'A10&gt;0', removeRows(10), 'A2:A3', 'A9&gt;0'],
    [
      'both ends, as with a filter',
      'A2:A20',
      '$A2&lt;&gt;$A1',
      [...removeRows(20), ...removeRows(2)],
      'A2:A18',
      '$A2&lt;&gt;$A1',
    ],
  ])('formats: %s', (_name, sqref, formula, ops, sqrefAfter, formulaAfter) => {
    expect(replay(format(sqref, formula), ops)).toBe(format(sqrefAfter, formulaAfter))
  })

  it.each([
    ['the first row', 'A2:D20', removeRows(2), 'A2:D19'],
    ['the row above the rule', 'A3:D20', removeRows(2), 'A2:D19'],
  ])('formats: a rule that compares with the row above, without %s', (_name, sqref, ops, after) => {
    const formula = (range: string): string => {
      const row = Number(/[0-9]+/.exec(range)![0])
      return `$A${row}&lt;&gt;$A${row - 1}`
    }
    expect(replay(format(sqref, formula(sqref)), ops)).toBe(format(after, formula(after)))
  })

  it('formats: spaces around the ranges are no range', () => {
    expect(replay(format(' A3:A9  C3 ', 'A3&gt;$A$2'), removeRows(1))).toBe(
      format('A2:A8 C2', 'A2&gt;$A$1'),
    )
  })

  it('formats: a rule for a text, which tests the cell itself', () => {
    const formula = (cell: string): string => `NOT(ISERROR(SEARCH("A2 late",${cell})))`
    expect(replay(format('A2:A20', formula('A2')), removeRows(2))).toBe(
      format('A2:A19', formula('A2')),
    )
  })

  it.each([
    ['the first row', 'A2:A20', 'B2&gt;0', removeRows(2), 'A2:A19', 'B2&gt;0'],
    ['the first range', 'C2:C9 A2:A9', 'D2&gt;5', removeColumn(2), 'A2:A9', 'B2&gt;5'],
  ])('validation: %s', (_name, sqref, formula, ops, sqrefAfter, formulaAfter) => {
    expect(replay(validation(sqref, 'custom', formula), ops)).toBe(
      validation(sqrefAfter, 'custom', formulaAfter),
    )
  })
})

it('removes a filter with its rows', () => {
  const filter = '<autoFilter ref="A2:C9"><filterColumn colId="0"/></autoFilter>'
  expect(replay(filter, removeRows(2, 8))).toBe('')
})

it('keeps the criteria of a filter on whole columns with their columns', () => {
  const filter = (ref: string, colId: number): string =>
    `<autoFilter ref="${ref}"><filterColumn colId="${colId}"><filters><filter val="x"/></filters></filterColumn></autoFilter>`
  expect(replay(filter('B:D', 2), removeColumn(2))).toBe(filter('B:C', 1))
  expect(replay(filter('B:D', 2), removeColumn(0))).toBe(filter('A:C', 2))
})

it('saves the rules of a table without its first row, and leaves the rest of the file alone', async () => {
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const row = (r: number, cells = r): string =>
    `<row r="${r}"><c r="A${r}"><v>${cells}</v></c><c r="B${r}"><v>${cells}</v></c></row>`
  const rest =
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
  const between =
    '<dataValidations count="1"><dataValidation type="whole" operator="between" sqref="B2:B4">' +
    '<formula1>A2</formula1><formula2>$D$2</formula2></dataValidation></dataValidations>'
  const twoRules = (sqref: string, limit: string): string =>
    `<conditionalFormatting sqref="${sqref}">` +
    '<cfRule type="expression" priority="1"><formula>$B2&gt;5</formula></cfRule>' +
    `<cfRule type="expression" priority="2"><formula>A2&lt;${limit}</formula></cfRule>` +
    '</conditionalFormatting>'
  const sheet = (rows: string, rules: string): string =>
    `<worksheet xmlns="${main}"><sheetData>${rows}</sheetData>${rules}${rest}</worksheet>`
  const zip = new JSZip()
  const relationships = (type: string, target: string): string =>
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rId1" Type="${office}/${type}" Target="${target}"/></Relationships>`
  zip.file('_rels/.rels', relationships('officeDocument', 'xl/workbook.xml'))
  zip.file('xl/_rels/workbook.xml.rels', relationships('worksheet', 'worksheets/sheet1.xml'))
  zip.file(
    'xl/workbook.xml',
    `<workbook xmlns="${main}" xmlns:r="${office}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    sheet([1, 2, 3, 4].map((r) => row(r)).join(''), twoRules('A2:B4', '$D$3') + between),
  )
  const source = await zip.generateAsync({ type: 'nodebuffer' })

  const mutation = await applyCellEditsToXlsx(
    source,
    [],
    [{ sheetName: SHEET, ops: removeRows(2) }],
  )
  expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
  const saved = await JSZip.loadAsync(mutation.buffer)
  expect(await saved.file('xl/worksheets/sheet1.xml')?.async('string')).toBe(
    sheet(
      row(1) + row(2, 3) + row(3, 4),
      twoRules('A2:B3', '$D$2') + between.replace('B2:B4', 'B2:B3').replace('$D$2', '#REF!'),
    ),
  )
})

describe('a range that is written from the bottom up', () => {
  it.each([
    ['an unrelated row', removeRows(20), '$B$10:$B$2'],
    ['a row above it', removeRows(1), '$B$9:$B$1'],
    ['a row of it', removeRows(5), '$B$9:$B$2'],
    ['its first and last row', removeRows(1, 2), '$B$8:$B$1'],
    ['all of its rows', removeRows(1, 12), '#REF!'],
    ['several blocks of rows', [...removeRows(9, 5), ...removeRows(2)], '$B$7:$B$2'],
  ])('keeps its cells without %s', (_name, ops, after) => {
    expect(replay(format('D30:D40', 'SUM($B$10:$B$2)&gt;5'), ops)).toContain(
      `<formula>SUM(${after})&gt;5</formula>`,
    )
    const inData = after === '#REF!' ? after : `Data!${after}`
    const name = (target: string): string => `<definedName name="Entries">${target}</definedName>`
    expect(shiftDefinedNames(name('Data!$B$10:$B$2'), SHEET, ops)).toBe(name(inData))
    const series = (target: string): string => `<c:val><c:numRef><c:f>${target}</c:f></c:numRef>`
    expect(shiftChartReferences(series('Data!$B$10:$B$2'), SHEET, ops)).toBe(series(inData))
  })

  it('can also be the range of a rule', () => {
    expect(replay(format('C20:A2', '$B2&gt;5'), removeRows(2))).toBe(format('C19:A2', '$B2&gt;5'))
  })
})

describe('references whose cells are all deleted', () => {
  it('become #REF! in the rules of the sheet', () => {
    expect(replay(format('A2:A9', 'A2&gt;$E$1+$E$2'), removeRows(1))).toBe(
      format('A1:A8', 'A1&gt;#REF!+$E$1'),
    )
    expect(replay(validation('C6:C9', 'list', '$A$2:$A$5'), removeRows(2, 4))).toBe(
      validation('C2:C5', 'list', '#REF!'),
    )
  })

  it('become #REF! in the rules and links of other sheets, in names and in charts', () => {
    const rest = (target: string): string =>
      format('B1:B9', `${target}&gt;3`) +
      validation('C1:C9', 'list', target) +
      `<hyperlinks><hyperlink ref="A2" location="${target}"/></hyperlinks>`
    expect(shiftCrossSheetFormulas(rest('Data!$A$2:$A$5'), SHEET, removeRows(2, 4))).toBe(
      rest('#REF!'),
    )
    const name = (target: string): string => `<definedName name="Entries">${target}</definedName>`
    expect(shiftDefinedNames(name('Data!$A$2:$A$5'), SHEET, removeRows(1, 9))).toBe(name('#REF!'))
    const series = (target: string): string => `<c:val><c:numRef><c:f>${target}</c:f></c:numRef>`
    expect(shiftChartReferences(series('Data!$A$2:$A$5'), SHEET, removeRows(1, 9))).toBe(
      series('#REF!'),
    )
  })

  it('are forgotten as the full range of filtered error bars, which Excel cannot open', () => {
    const plus = (full: string, shown: string): string =>
      `<c:errBars><c:plus><c:numRef>${full}<c:f>${shown}</c:f></c:numRef></c:plus></c:errBars>`
    const full =
      '<c:extLst><c:ext uri="{1}"><c15:fullRef><c15:sqref>Data!$E$2:$E$5</c15:sqref></c15:fullRef></c:ext></c:extLst>'
    expect(
      shiftChartReferences(plus(full, 'Data!$E$2:$E$4'), SHEET, [
        { kind: 'remove-cols', index: 4, count: 1 },
      ]),
    ).toBe(plus('', '#REF!'))
  })

  it('still abort in the formula of a cell', () => {
    const cell = '<row r="9"><c r="A9"><f>Data!A2*2</f><v>4</v></c></row>'
    const xml = `<worksheet><sheetData>${cell}</sheetData></worksheet>`
    expect(() => applyStructuralOps(xml, removeRows(2), SHEET)).toThrow(StructuralShiftError)
    expect(() => shiftCrossSheetFormulas(xml, SHEET, removeRows(2))).toThrow(StructuralShiftError)
  })
})
