/**
 * Excel `horizontal="centerContinuous"` (Center Across Selection): a cell's
 * text centers across the run of trailing blank cells that share the format.
 * The loader hands every such cell the grid's center-across alignment and
 * never wraps it; the painter and the print layout find the run themselves.
 */
import { WrapStrategy, type ICellData, type IStyleData } from '@univerjs/core'
import { FontCache } from '@univerjs/engine-render'
import { beforeAll, describe, expect, it } from 'vitest'

import { CENTER_ACROSS_ALIGN, centerAcrossRunEnd, isBlankCell } from '../src/renderer/center-across'
import { centerContinuousRunEnds, patchWorksheetRangeInner } from '../src/renderer/univer-sync'
import type { WorkbookCellStyle, WorkbookRangeResult } from '../src/shared/desktop-api'

const centerContinuous: WorkbookCellStyle = {
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  wrapText: true,
  diagonalUp: false,
  diagonalDown: false,
  horizontalAlignment: 'centerContinuous',
}

const plain: WorkbookCellStyle = { ...centerContinuous, horizontalAlignment: undefined }

const COLUMN_WIDTH = 20
const RANGE = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 5 }

function patchedMatrix(
  cells: WorkbookRangeResult['cells'],
  styles: readonly WorkbookCellStyle[] = [centerContinuous, plain],
): ICellData[][] {
  let captured: ICellData[][] = []
  const worksheet = {
    getRange: () => ({
      setValues: (matrix: ICellData[][]) => {
        captured = matrix
      },
    }),
    getSheet: () => ({ getMergedCell: () => null, getColumnWidth: () => COLUMN_WIDTH }),
  }
  patchWorksheetRangeInner(worksheet as never, undefined, RANGE, cells, styles, [], [], null, false)
  return captured
}

describe('centerContinuous cells in the grid', () => {
  it('carries the alignment on every cell of the run and leaves no run marker', () => {
    const matrix = patchedMatrix([
      { row: 0, column: 0, value: 'Title', styleIndex: 0 },
      { row: 0, column: 1, value: null, styleIndex: 0 },
      { row: 0, column: 2, value: null, styleIndex: 0 },
      { row: 0, column: 3, value: 'stops the run', styleIndex: 1 },
    ])
    for (const column of [0, 1, 2]) {
      expect((matrix[0]?.[column]?.s as IStyleData).ht).toBe(CENTER_ACROSS_ALIGN)
      expect(matrix[0]?.[column]?.custom).toBeUndefined()
    }
    expect((matrix[0]?.[3]?.s as IStyleData).ht).toBeUndefined()
  })

  it('never wraps centerContinuous text', () => {
    const matrix = patchedMatrix([{ row: 0, column: 0, value: 'Alone', styleIndex: 0 }])
    // wrapText is set in the xf but Excel keeps the title on one line.
    expect((matrix[0]?.[0]?.s as IStyleData).tb).toBe(WrapStrategy.OVERFLOW)
  })
})

describe('the run a center-across cell centers over', () => {
  it('takes the cells after it while they continue the run', () => {
    const continues = new Set([1, 2, 4])
    expect(centerAcrossRunEnd(0, 9, (column) => continues.has(column))).toBe(2)
    expect(centerAcrossRunEnd(3, 9, (column) => continues.has(column))).toBe(4)
    expect(centerAcrossRunEnd(5, 9, (column) => continues.has(column))).toBe(5)
  })

  it('stops at the last column', () => {
    expect(centerAcrossRunEnd(0, 3, () => true)).toBe(3)
  })

  it('counts a formula, rich text or a value as content, an empty string as blank', () => {
    expect(isBlankCell(null)).toBe(true)
    expect(isBlankCell({})).toBe(true)
    expect(isBlankCell({ v: '' })).toBe(true)
    expect(isBlankCell({ v: 0 })).toBe(false)
    expect(isBlankCell({ f: '=A1&""' })).toBe(false)
    expect(isBlankCell({ si: 'x1' })).toBe(false)
    expect(isBlankCell({ p: {} })).toBe(false)
  })
})

describe('centerContinuous runs in the file cells', () => {
  const ends = (cells: WorkbookRangeResult['cells']): Record<string, number> => {
    const out: Record<string, number> = {}
    for (const [row, rowEnds] of centerContinuousRunEnds(cells, RANGE, [centerContinuous, plain])) {
      for (const [column, end] of rowEnds) out[`${row}:${column}`] = end
    }
    return out
  }

  it('ends the run at the next content cell, which anchors its own run', () => {
    expect(
      ends([
        { row: 0, column: 0, value: 'A', styleIndex: 0 },
        { row: 0, column: 1, value: 'B', styleIndex: 0 },
        { row: 0, column: 2, value: null, styleIndex: 0 },
      ]),
    ).toEqual({ '0:1': 2 })
  })

  it('treats formula cells as content that ends a run', () => {
    expect(
      ends([
        { row: 0, column: 0, value: 'Title', styleIndex: 0 },
        { row: 0, column: 1, value: null, styleIndex: 0 },
        { row: 0, column: 2, value: null, formula: 'A1&""', styleIndex: 0 },
      ]),
    ).toEqual({ '0:0': 1 })
  })
})

describe('shrinkToFit on a centerContinuous anchor', () => {
  const shrinkAnchor: WorkbookCellStyle = {
    ...centerContinuous,
    wrapText: false,
    shrinkToFit: true,
    fontSize: 9,
  }

  beforeAll(() => {
    // Every glyph is half an em wide: 'ABCDEF' at 9pt (12px) measures 36px.
    const ctx = {
      font: '',
      textBaseline: 'alphabetic',
      measureText(text: string) {
        const match = /([\d.]+)pt/.exec(this.font)
        const px = match ? (Number(match[1]) * 96) / 72 : 0
        return {
          width: text.length * px * 0.5,
          fontBoundingBoxAscent: px * 0.75,
          fontBoundingBoxDescent: px * 0.25,
        }
      },
    }
    ;(FontCache as unknown as { _context: unknown })._context = ctx
  })

  it('measures the shrink budget across the run, not the anchor column', () => {
    // Run A:D = 80px (75px budget) holds the 36px label at 9pt.
    const matrix = patchedMatrix(
      [
        { row: 0, column: 0, value: 'ABCDEF', styleIndex: 0 },
        { row: 0, column: 1, value: null, styleIndex: 0 },
        { row: 0, column: 2, value: null, styleIndex: 0 },
        { row: 0, column: 3, value: null, styleIndex: 0 },
      ],
      [shrinkAnchor],
    )
    expect((matrix[0]?.[0]?.s as IStyleData).fs).toBe(9)
  })

  it('still shrinks a single-cell run against its own column', () => {
    // 20px column (15px budget): 9pt * 15 / 36 -> 3pt.
    const matrix = patchedMatrix(
      [{ row: 0, column: 0, value: 'ABCDEF', styleIndex: 0 }],
      [shrinkAnchor],
    )
    expect((matrix[0]?.[0]?.s as IStyleData).fs).toBe(3)
  })
})
