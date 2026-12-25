/**
 * Deleting the rows that a filter shows is one op for each block of them, and
 * its undo is one insert for each. A run of these is replayed in one pass. It
 * has to give what a pass for each op gives.
 */
import { describe, expect, it } from 'vitest'

import {
  applyStructuralOps,
  materializeSharedFormulaGroups,
  shiftChartReferences,
  shiftCrossSheetFormulas,
  shiftDefinedNames,
  shiftDrawingAnchors,
  type StructuralOp,
} from '../src/gateway/xlsx-structure'

const ROWS = 40

/** Repeatable random integers from 0 up to `below`. */
function randomIntegers(seed: number): (below: number) => number {
  let state = seed
  return (below) => {
    state = (state * 1_103_515_245 + 12_345) % 2_147_483_648
    return Math.floor((state / 2_147_483_648) * below)
  }
}

/** Blocks of rows below the header row, from the bottom up, as the grid deletes them. */
function deletedBlocks(random: (below: number) => number): StructuralOp[] {
  const ops: StructuralOp[] = []
  for (let end = ROWS - 1 - random(3); end >= 1;) {
    const count = Math.min(end, 1 + random(3))
    ops.push({ kind: 'remove-rows', index: end - count + 1, count })
    end -= count + 1 + random(4)
  }
  return ops
}

function undone(deletions: readonly StructuralOp[]): StructuralOp[] {
  return [...deletions].reverse().map((op) => ({ ...op, kind: 'insert-rows' }) as StructuralOp)
}

/** Row 1 is never deleted, so a range from there on always has a row left. */
function worksheet(random: (below: number) => number): string {
  const rows: string[] = []
  for (let row = 1; row <= ROWS; row += 1) {
    if (row > 1 && random(8) === 0) continue
    const shared =
      row < 5 || row > 30
        ? ''
        : row === 5
          ? '<c r="D5"><f t="shared" ref="D5:D30" si="0">SUM(A$1:A5)+B5</f></c>'
          : `<c r="D${row}"><f t="shared" si="0"/></c>`
    rows.push(
      `<row r="${row}" spans="1:4"><c r="A${row}"><v>${row}</v></c><c r="B${row}"><f>A${row}*2</f></c>` +
        `<c r="C${row}"><f>SUM($A$1:A${row})-Other!A${row}</f></c>${shared}</row>`,
    )
  }
  const range = (columns: string): string => {
    const start = 1 + random(ROWS)
    return `${columns[0]}${start}:${columns[1]}${Math.min(ROWS, start + random(9))}`
  }
  const merges = [range('EF'), range('GH'), range('IJ')]
  return (
    `<worksheet><dimension ref="A1:J${ROWS}"/><sheetData>${rows.join('')}</sheetData>` +
    `<autoFilter ref="A1:D${ROWS}"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter>` +
    `<mergeCells count="3">${merges.map((ref) => `<mergeCell ref="${ref}"/>`).join('')}</mergeCells>` +
    `<conditionalFormatting sqref="${range('AA')} ${range('BC')} C${1 + random(ROWS)}"><cfRule type="expression" priority="1"><formula>SUM($A$1:$A${ROWS})&gt;3</formula></cfRule></conditionalFormatting>` +
    `<dataValidations count="1"><dataValidation type="list" sqref="${range('AB')}"><formula1>$A$1:$A${ROWS}</formula1></dataValidation></dataValidations>` +
    `<hyperlinks><hyperlink ref="B${1 + random(ROWS)}" location="Data!A1"/></hyperlinks></worksheet>`
  )
}

/** Pictures from a random row to one at most eight rows further down. */
function drawing(random: (below: number) => number): string {
  const mark = (kind: string, row: number): string =>
    `<xdr:${kind}><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>9525</xdr:rowOff></xdr:${kind}>`
  const anchors = Array.from({ length: 6 }, () => {
    const from = random(ROWS)
    return `<xdr:twoCellAnchor>${mark('from', from)}${mark('to', from + random(9))}</xdr:twoCellAnchor>`
  })
  return `<xdr:wsDr>${anchors.join('')}</xdr:wsDr>`
}

const OTHER_SHEET =
  `<worksheet><sheetData><row r="1"><c r="A1"><f>SUM(Data!A1:A${ROWS})+Data!A1+A20</f></c></row>` +
  '<row r="2"><c r="A2"><f t="shared" ref="A2:A9" si="3">SUM(Data!A$1:A4)</f></c></row>' +
  Array.from(
    { length: 7 },
    (_, row) => `<row r="${row + 3}"><c r="A${row + 3}"><f t="shared" si="3"/></c></row>`,
  ).join('') +
  '</sheetData><conditionalFormatting sqref="B1:B9"><cfRule type="expression" priority="1"><formula>COUNT(Data!$A$1:$A$30)&gt;3</formula></cfRule></conditionalFormatting>' +
  '<hyperlinks><hyperlink ref="A2" location="Data!A1:B12"/></hyperlinks></worksheet>'
const NAMES = `<definedName name="Years">Data!$A$1:$A$${ROWS}</definedName><definedName name="Top">Data!$A$1</definedName>`
const CHART = `<c:f>Data!$B$1:$B$${ROWS}</c:f><c:f>Other!$B$1:$B$9</c:f>`

interface Parts {
  readonly sheet: string
  readonly otherSheet: string
  readonly names: string
  readonly chart: string
  readonly drawing: string
}

function replay(parts: Parts, ops: readonly StructuralOp[]): Parts {
  return {
    sheet: applyStructuralOps(parts.sheet, ops, 'Data'),
    otherSheet: shiftCrossSheetFormulas(parts.otherSheet, 'Data', ops),
    names: shiftDefinedNames(parts.names, 'Data', ops),
    chart: shiftChartReferences(parts.chart, 'Data', ops),
    drawing: shiftDrawingAnchors(parts.drawing, ops),
  }
}

/** One pass can keep a shared formula that several passes write out, so all are written out. */
function writtenOut(parts: Parts): Parts {
  const write = (xml: string): string =>
    materializeSharedFormulaGroups(
      xml,
      () => true,
      () => false,
      'throw',
    )
  return { ...parts, sheet: write(parts.sheet), otherSheet: write(parts.otherSheet) }
}

describe('a run of row deletions or inserts', () => {
  it('gives what one op at a time gives', () => {
    for (let seed = 1; seed <= 150; seed += 1) {
      const random = randomIntegers(seed)
      const parts = {
        sheet: worksheet(random),
        otherSheet: OTHER_SHEET,
        names: NAMES,
        chart: CHART,
        drawing: drawing(random),
      }
      const deletions = deletedBlocks(random)
      expect(deletions.length).toBeGreaterThan(3)
      for (const ops of [deletions, undone(deletions), [...deletions, ...undone(deletions)]]) {
        const oneByOne = ops.reduce((current, op) => replay(current, [op]), parts)
        expect(writtenOut(replay(parts, ops)), `seed ${seed}`).toEqual(writtenOut(oneByOne))
      }
    }
  })

  it('gives the same in any order, and between other ops', () => {
    for (let seed = 1; seed <= 300; seed += 1) {
      const random = randomIntegers(seed)
      const sheet = worksheet(random).replace(/<f\b[^>]*\/>|<f\b[^>]*>[^<]*<\/f>/g, '')
      const ops = Array.from({ length: 2 + random(7) }, (): StructuralOp => {
        const index = 1 + random(ROWS - 4)
        if (random(9) === 0) {
          return { kind: 'set-rows-hidden', start: index, end: index + 1, hidden: true }
        }
        const kind = random(2) === 0 ? 'remove-rows' : 'insert-rows'
        return { kind, index, count: 1 + random(3) }
      })
      const oneByOne = ops.reduce((xml, op) => applyStructuralOps(xml, [op], 'Data'), sheet)
      expect(applyStructuralOps(sheet, ops, 'Data'), `seed ${seed}`).toBe(oneByOne)
    }
  })

  it('refuses to delete a row that a formula elsewhere needs', () => {
    const needed =
      '<worksheet><sheetData><row r="1"><c r="A1"><f>Data!A6</f></c></row></sheetData></worksheet>'
    const ops: StructuralOp[] = [
      { kind: 'remove-rows', index: 9, count: 2 },
      { kind: 'remove-rows', index: 5, count: 1 },
    ]
    expect(() => shiftCrossSheetFormulas(needed, 'Data', ops)).toThrow(/deleted range \(A6\)/)
  })

  describe('with two inserts around a range written from the bottom up', () => {
    const inserts: StructuralOp[] = [
      { kind: 'insert-rows', index: 3, count: 1 },
      { kind: 'insert-rows', index: 8, count: 1 },
    ]

    it('moves both ends of the range', () => {
      const sheet =
        '<worksheet><sheetData><row r="1"><c r="D1"><f>SUM(B12:B2)</f></c></row></sheetData></worksheet>'
      expect(applyStructuralOps(sheet, inserts, 'Data')).toContain('<f>SUM(B14:B2)</f>')
      const other =
        '<worksheet><sheetData><row r="1"><c r="A1"><f>SUM(Data!B12:B2)</f></c></row></sheetData></worksheet>'
      expect(shiftCrossSheetFormulas(other, 'Data', inserts)).toContain('SUM(Data!B14:B2)')
      const names = '<definedName name="N">Data!$B$12:$B$2</definedName>'
      expect(shiftDefinedNames(names, 'Data', inserts)).toContain('Data!$B$14:$B$2')
    })

    it('does the same for a sum that is filled past the end of its range', () => {
      const filled = [10, 11, 12]
        .map((row) => `<row r="${row}"><c r="C${row}"><f t="shared" si="0"/></c></row>`)
        .join('')
      const sheet = `<worksheet><sheetData><row r="9"><c r="C9"><f t="shared" ref="C9:C12" si="0">SUM(B9:B$10)</f></c></row>${filled}</sheetData></worksheet>`
      const oneByOne = inserts.reduce((xml, op) => applyStructuralOps(xml, [op], 'Data'), sheet)
      expect(applyStructuralOps(sheet, inserts, 'Data')).toBe(oneByOne)
    })
  })

  it('drops a rule with its cells, whatever its formula refers to', () => {
    const sheet =
      '<worksheet><sheetData><row r="3"><c r="A3"/></row><row r="9"><c r="A9"/></row></sheetData>' +
      '<conditionalFormatting sqref="A9:B9"><cfRule type="expression" priority="1"><formula>$A$3&gt;5</formula></cfRule></conditionalFormatting></worksheet>'
    const ops: StructuralOp[] = [
      { kind: 'remove-rows', index: 8, count: 1 },
      { kind: 'remove-rows', index: 2, count: 1 },
    ]
    expect(applyStructuralOps(sheet, ops, 'Data')).toBe(
      '<worksheet><sheetData></sheetData></worksheet>',
    )
  })

  // A pass for each of the 3,000 blocks took more than a minute.
  it('replays every second row of a long list', { timeout: 20_000 }, () => {
    const rows = Array.from(
      { length: 6_001 },
      (_, row) =>
        `<row r="${row + 1}"><c r="A${row + 1}"><v>${row}</v></c><c r="B${row + 1}"><f>A${row + 1}*2</f></c></row>`,
    )
    const ops = Array.from({ length: 3_000 }, (_, block): StructuralOp => {
      return { kind: 'remove-rows', index: 5_999 - 2 * block, count: 1 }
    })
    const xml = applyStructuralOps(
      `<worksheet><sheetData>${rows.join('')}</sheetData></worksheet>`,
      ops,
      'Data',
    )
    expect(xml.match(/<row /g)).toHaveLength(3_001)
    expect(xml).toContain(
      '<row r="3001"><c r="A3001"><v>6000</v></c><c r="B3001"><f>A3001*2</f></c></row>',
    )
  })
})
