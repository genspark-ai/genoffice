/**
 * Changing how a cell looks leaves its formula alone.
 *
 * The formula plugin takes every cell that is written without a formula as one
 * that has lost its formula. That is right for `{ v: 5 }`, but not for
 * `{ s: { pd: { l: 9 } } }`, which is what `range.setValue({ s })` writes. Only
 * Univer's own format commands (SetStyleCommand and three others) are exempt.
 * So the indent buttons took the formula away, and so did the journal overlay,
 * which writes the formats of the session again when an area is loaded again:
 * after the next inserted row, a formula cell that had been made bold was empty.
 */
import { ObjectMatrix, type ICellData, type Nullable } from '@univerjs/core'
import { FormulaDataModel } from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

type Cells = Parameters<FormulaDataModel['updateFormulaData']>[2]

/// What the formula plugin calls before cells are written, each time with these cells.
const FOLLOWERS = [
  'updateFormulaData',
  'updateArrayFormulaCellData',
  'updateArrayFormulaRange',
  'updateImageFormulaData',
] as const

function changesContent(cell: Nullable<ICellData>): boolean {
  if (!cell) return true
  for (const key in cell) {
    if (key !== 's' && key !== 'custom' && cell[key as keyof ICellData] !== undefined) return true
  }
  return false
}

/// The written cells without those that only get another look.
export function cellsWithNewContent(cells: Cells): Cells {
  const result = new ObjectMatrix<Nullable<ICellData>>()
  new ObjectMatrix(cells).forValue((row, column, cell) => {
    if (changesContent(cell)) result.setValue(row, column, cell)
  })
  return result.getMatrix()
}

export function installFormulaKeepOnFormat(runtime: UniverRuntime): { dispose(): void } {
  const model = runtime.univer.__getInjector().get(FormulaDataModel)
  const restore = FOLLOWERS.map((name) => {
    const original = model[name] as (unitId: string, sheetId: string, cells: Cells) => unknown
    const follow: typeof original = (unitId, sheetId, cells) =>
      original.call(model, unitId, sheetId, cellsWithNewContent(cells))
    Object.assign(model, { [name]: follow })
    return () => Object.assign(model, { [name]: original })
  })
  return {
    dispose() {
      for (const undo of restore) undo()
    },
  }
}
