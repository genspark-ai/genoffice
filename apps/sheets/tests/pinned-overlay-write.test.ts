import { CellValueType } from '@univerjs/core'
import { describe, expect, it } from 'vitest'

import { applyPinnedOverlay } from '../src/renderer/univer-sync'
import type { PinnedClosureCell } from '../src/renderer/univer-state'

interface Write {
  row: number
  column: number
  rows: number
  columns: number
  value: unknown
}

function overlayWrites(
  overlay: ReadonlyMap<string, PinnedClosureCell>,
  range: { startRow: number; endRow: number; startColumn: number; endColumn: number },
  previous?: typeof range,
): Write[] {
  const writes: Write[] = []
  const worksheet = {
    getRange: (row: number, column: number, rows: number, columns: number) => ({
      setValues: (value: unknown) => writes.push({ row, column, rows, columns, value }),
    }),
  }
  applyPinnedOverlay(worksheet as never, overlay, previous, range)
  return writes
}

const WINDOW = { startRow: 0, endRow: 99, startColumn: 0, endColumn: 10 }

describe('recalculated values written over a loaded range', () => {
  it('go to the grid in one write, however many cells there are', () => {
    const overlay = new Map<string, PinnedClosureCell>()
    for (let row = 1; row <= 60; row += 1) overlay.set(`${row}:10`, { v: row * 2 })
    overlay.set('5:3', { v: 'text' })
    overlay.set('7:3', { v: '' })
    overlay.set('8:3', { v: null })
    overlay.set('9:3', { f: '=A1+1', v: 4 })
    overlay.set('10:3', { f: '=A1&"x"', v: 'ax' })

    const writes = overlayWrites(overlay, WINDOW)
    expect(writes).toHaveLength(1)
    const [write] = writes
    expect([write!.row, write!.column, write!.rows, write!.columns]).toEqual([1, 3, 60, 8])
    const cells = write!.value as Record<number, Record<number, unknown>>
    expect(Object.keys(cells)).toHaveLength(60)
    expect(cells[1]).toEqual({ 10: { v: 2 } })
    expect(cells[60]).toEqual({ 10: { v: 120 } })
    expect(cells[5]).toEqual({ 3: { v: 'text', t: CellValueType.STRING }, 10: { v: 10 } })
    expect(cells[7]![3]).toEqual({ v: '' })
    expect(cells[8]![3]).toEqual({ v: null })
    expect(cells[9]![3]).toEqual({ f: '=A1+1', v: 4 })
    expect(cells[10]![3]).toEqual({ f: '=A1&"x"', v: 'ax', t: CellValueType.STRING })
  })

  it('leaves out cells outside the range, and keeps those of the range just left', () => {
    const overlay = new Map<string, PinnedClosureCell>([
      ['20:2', { v: 1 }],
      ['150:2', { v: 2 }],
      ['400:2', { v: 3 }],
      ['20:40', { v: 4 }],
    ])
    expect(overlayWrites(overlay, WINDOW)).toEqual([
      { row: 20, column: 2, rows: 1, columns: 1, value: { 20: { 2: { v: 1 } } } },
    ])
    const previous = { ...WINDOW, startRow: 100, endRow: 199 }
    expect(overlayWrites(overlay, WINDOW, previous)).toEqual([
      {
        row: 20,
        column: 2,
        rows: 131,
        columns: 1,
        value: { 20: { 2: { v: 1 } }, 150: { 2: { v: 2 } } },
      },
    ])
  })

  it('writes nothing when no cell falls in the range', () => {
    expect(overlayWrites(new Map([['500:1', { v: 1 }]]), WINDOW)).toEqual([])
    expect(overlayWrites(new Map(), WINDOW)).toEqual([])
  })
})
