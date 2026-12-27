/**
 * A range written from the bottom up (B10:B2) is the same rows as B2:B10. A
 * row deletion moves it the same way, whether its ops run one at a time or as
 * one pass, and it stays written the way it was.
 */
import { describe, expect, it } from 'vitest'

import { applyStructuralOps, type StructuralOp } from '../src/gateway/xlsx-structure'

function worksheet(range: string): string {
  const rows = Array.from(
    { length: 40 },
    (_, index) => `<row r="${index + 1}"><c r="A${index + 1}"><v>1</v></c></row>`,
  )
  return (
    `<worksheet><dimension ref="A1:J41"/><sheetData>${rows.join('')}` +
    `<row r="41"><c r="A41"><f>SUM(${range})</f></c></row></sheetData>` +
    `<mergeCells count="1"><mergeCell ref="${range.replaceAll('$', '')}"/></mergeCells>` +
    `<conditionalFormatting sqref="${range.replaceAll('$', '')}"><cfRule type="expression" priority="1"><formula>1</formula></cfRule></conditionalFormatting></worksheet>`
  )
}

function ranges(xml: string): string[] {
  return [...xml.matchAll(/<f>SUM\(([^)]*)\)<\/f>|mergeCell ref="([^"]*)"|sqref="([^"]*)"/g)].map(
    (match) => match[1] ?? match[2] ?? match[3] ?? '',
  )
}

const remove = (index: number, count: number): StructuralOp => ({
  kind: 'remove-rows',
  index,
  count,
})

const CASES: { name: string; ops: StructuralOp[]; forward: string; reversed: string }[] = [
  {
    name: 'rows below it',
    ops: [remove(19, 2), remove(14, 2)],
    forward: 'B2:B10',
    reversed: 'B10:B2',
  },
  {
    name: 'rows inside it',
    ops: [remove(6, 1), remove(3, 1)],
    forward: 'B2:B8',
    reversed: 'B8:B2',
  },
  { name: 'its last rows', ops: [remove(8, 4), remove(4, 1)], forward: 'B2:B7', reversed: 'B7:B2' },
  {
    name: 'its first rows',
    ops: [remove(14, 2), remove(0, 3)],
    forward: 'B1:B7',
    reversed: 'B7:B1',
  },
  { name: 'one block inside it', ops: [remove(4, 2)], forward: 'B2:B8', reversed: 'B8:B2' },
]

describe('a range written from the bottom up, when rows are deleted', () => {
  for (const { name, ops, forward, reversed } of CASES) {
    it(`moves like the same range written from the top down: ${name}`, () => {
      const onePass = (range: string): string[] =>
        ranges(applyStructuralOps(worksheet(range), ops, 'Data'))
      const oneByOne = (range: string): string[] =>
        ranges(ops.reduce((xml, op) => applyStructuralOps(xml, [op], 'Data'), worksheet(range)))
      expect(onePass('B2:B10')).toEqual([forward, forward, forward])
      expect(onePass('B10:B2')).toEqual([reversed, reversed, reversed])
      expect(oneByOne('B10:B2')).toEqual([reversed, reversed, reversed])
    })
  }

  it('keeps each end absolute or relative as it was', () => {
    const [formula] = ranges(applyStructuralOps(worksheet('B$10:B2'), [remove(4, 2)], 'Data'))
    expect(formula).toBe('B$8:B2')
  })

  it('is gone when all of its rows are', () => {
    const xml = applyStructuralOps(
      worksheet('B10:B2').replace(/<row r="41">.*?<\/row>/, ''),
      [remove(0, 12)],
      'Data',
    )
    expect(xml).not.toContain('mergeCell ref')
    expect(xml).not.toContain('sqref')
  })
})
