import { describe, expect, it } from 'vitest'
import type { ISelectionCell } from '@univerjs/core'
import type { ISelectionWithStyle } from '@univerjs/sheets'
import {
  backwardStepKind,
  strandedBackwardStep,
  wrapToLastCell,
} from '../src/renderer/backward-tab'

function primaryAt(row: number, column: number, endRow = row, endColumn = column): ISelectionCell {
  return {
    startRow: row,
    startColumn: column,
    endRow,
    endColumn,
    actualRow: row,
    actualColumn: column,
    isMerged: endRow !== row || endColumn !== column,
    isMergedMainCell: endRow !== row || endColumn !== column,
  }
}

function selection(
  range: [number, number, number, number],
  primary: ISelectionCell | null,
): ISelectionWithStyle {
  const [startRow, startColumn, endRow, endColumn] = range
  return { range: { startRow, startColumn, endRow, endColumn }, primary, style: null }
}

describe('backwardStepKind', () => {
  it('a lone cell takes the repaired upstream step', () => {
    expect(backwardStepKind([selection([2, 2, 2, 2], primaryAt(2, 2))])).toBe('cell')
  })

  it('a lone merged cell is one cell too', () => {
    expect(backwardStepKind([selection([2, 2, 3, 4], primaryAt(2, 2, 3, 4))])).toBe('cell')
  })

  it('the first cell of a range wraps', () => {
    expect(backwardStepKind([selection([6, 1, 7, 2], primaryAt(6, 1))])).toBe('wrap')
  })

  it('a single cell that is the first of several selections wraps', () => {
    expect(
      backwardStepKind([selection([2, 2, 2, 2], primaryAt(2, 2)), selection([6, 1, 7, 2], null)]),
    ).toBe('wrap')
  })

  it('leaves the rest to upstream', () => {
    // inside a range
    expect(backwardStepKind([selection([6, 1, 7, 2], primaryAt(6, 2))])).toBeNull()
    // the active cell is in a later selection
    expect(
      backwardStepKind([selection([2, 2, 2, 2], null), selection([6, 1, 7, 2], primaryAt(6, 1))]),
    ).toBeNull()
    expect(backwardStepKind([])).toBeNull()
  })
})

describe('wrapToLastCell', () => {
  const cellAt = (row: number, column: number): ISelectionCell => primaryAt(row, column)

  it('moves the active cell to the last cell of the range and keeps the range', () => {
    const wrapped = wrapToLastCell([selection([6, 1, 7, 2], primaryAt(6, 1))], cellAt)
    expect(wrapped).toHaveLength(1)
    expect(wrapped[0]?.range).toEqual({ startRow: 6, startColumn: 1, endRow: 7, endColumn: 2 })
    expect(wrapped[0]?.primary).toMatchObject({ actualRow: 7, actualColumn: 2 })
  })

  it('goes to the last of several selections', () => {
    const wrapped = wrapToLastCell(
      [selection([2, 2, 2, 2], primaryAt(2, 2)), selection([6, 1, 7, 2], null)],
      cellAt,
    )
    expect(wrapped[0]?.primary).toBeNull()
    expect(wrapped[1]?.primary).toMatchObject({ actualRow: 7, actualColumn: 2 })
  })

  it('lands on the whole merge that closes the range', () => {
    const wrapped = wrapToLastCell([selection([6, 1, 9, 3], primaryAt(6, 1))], () =>
      primaryAt(8, 2, 9, 3),
    )
    expect(wrapped[0]?.primary).toMatchObject({
      startRow: 8,
      startColumn: 2,
      endRow: 9,
      endColumn: 3,
      actualRow: 8,
      actualColumn: 2,
    })
  })

  it('does not touch the selections it was given', () => {
    const given = [selection([6, 1, 7, 2], primaryAt(6, 1))]
    wrapToLastCell(given, cellAt)
    expect(given[0]?.primary).toMatchObject({ actualRow: 6, actualColumn: 1 })
  })
})

describe('strandedBackwardStep', () => {
  it('finds the step left beside a selection that lost its active cell', () => {
    const payload = [selection([2, 3, 2, 3], null)]
    const step = selection([2, 2, 2, 2], primaryAt(2, 2))
    ;(payload as unknown as Record<number, ISelectionWithStyle>)[-1] = step
    expect(strandedBackwardStep(payload)).toBe(step)
  })

  it('ignores ordinary payloads', () => {
    expect(strandedBackwardStep([selection([2, 2, 2, 2], primaryAt(2, 2))])).toBeNull()
    expect(strandedBackwardStep([selection([2, 2, 2, 2], null)])).toBeNull()
    expect(strandedBackwardStep([])).toBeNull()
  })
})
