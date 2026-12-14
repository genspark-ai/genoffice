import { describe, expect, it } from 'vitest'
import type { Block } from '@genoffice/docx-engine'
import {
  CELL_BLOCKS,
  CHARS_PER_BLOCK,
  HUGE_DOC_REFUSE_WEIGHT,
  LARGE_DOC_READ_ONLY_WEIGHT,
  LITE_DOC_WEIGHT,
  docParagraphCount,
  docTableCells,
  docTextLength,
  docTextWeight,
  docWeight,
  openTierFor,
} from '../src/renderer/large-document'

describe('openTierFor', () => {
  it('tiers by weight with inclusive lower bounds', () => {
    expect(openTierFor(0)).toBe('normal')
    expect(openTierFor(LITE_DOC_WEIGHT)).toBe('normal')
    expect(openTierFor(LITE_DOC_WEIGHT + 1)).toBe('lite')
    expect(openTierFor(LARGE_DOC_READ_ONLY_WEIGHT)).toBe('lite')
    expect(openTierFor(LARGE_DOC_READ_ONLY_WEIGHT + 1)).toBe('readOnly')
    expect(openTierFor(HUGE_DOC_REFUSE_WEIGHT)).toBe('readOnly')
    expect(openTierFor(HUGE_DOC_REFUSE_WEIGHT + 1)).toBe('refuse')
  })

  it('turns spelling off by text weight, not by table cells', () => {
    expect(openTierFor(LITE_DOC_WEIGHT * 2, LITE_DOC_WEIGHT)).toBe('normal')
    expect(openTierFor(LITE_DOC_WEIGHT * 2, LITE_DOC_WEIGHT + 1)).toBe('lite')
    expect(openTierFor(LARGE_DOC_READ_ONLY_WEIGHT + 1, 0)).toBe('readOnly')
  })
})

const para = (text: string): Block =>
  ({ id: 'p', type: 'paragraph', docxIndex: null, originalXml: null, runs: [{ text }] }) as Block

const table = (cells: string[][], nested?: Block): Block =>
  ({
    id: 't',
    type: 'table',
    docxIndex: null,
    originalXml: null,
    table: {
      rows: cells.map((row) =>
        row.map((text) => ({
          paras: [text],
          ...(nested ? { nestedTables: [nested.table] } : {}),
        })),
      ),
    },
  }) as unknown as Block

describe('docWeight', () => {
  it('counts blocks plus characters of paragraph runs and table cells, nested tables included', () => {
    const blocks = [para('a'.repeat(220)), table([['bb', 'cc']], table([['dddd']]))]
    expect(docTextLength(blocks)).toBe(220 + 4 + 4 + 4)
    // two outer cells, each holding the one-cell nested table
    expect(docTableCells(blocks)).toBe(4)
    expect(docWeight(blocks)).toBe(2 + 4 * CELL_BLOCKS + Math.round(232 / CHARS_PER_BLOCK))
  })

  it('weighs a big table by its cells, not as the one block it is', () => {
    // a correspondence log: one 900-row, 10-column table of short cells
    const cells = Array.from({ length: 900 }, () => Array.from({ length: 10 }, () => 'reply'))
    const log = [para('Opening'), table(cells)]
    expect(docTableCells(log)).toBe(9000)
    expect(docWeight(log)).toBeGreaterThan(LITE_DOC_WEIGHT * 10)
    // short cells are little text: spelling stays on
    expect(openTierFor(docWeight(log), docTextWeight(log))).toBe('normal')
    // twice that is past the read-only line: it would not fit the memory an
    // editable open needs
    const twice = [para('Opening'), table([...cells, ...cells])]
    expect(openTierFor(docWeight(twice), docTextWeight(twice))).toBe('readOnly')
  })

  it('counts the paragraphs a reader sees, those in cells included', () => {
    const blocks = [
      para('a'),
      para('b'),
      table(
        [
          ['x', 'y'],
          ['z', ''],
        ],
        table([['n']]),
      ),
    ]
    // 2 top-level + 4 cells (an empty cell still holds its paragraph) + 4 nested
    expect(docParagraphCount(blocks)).toBe(2 + 4 + 4)
  })

  it('a long-paragraph document outweighs a short one with more blocks', () => {
    const short = Array.from({ length: 300 }, () => para('x'.repeat(100)))
    const long = Array.from({ length: 100 }, () => para('x'.repeat(700)))
    expect(docWeight(long)).toBeGreaterThan(docWeight(short))
  })
})
