/**
 * Formulas keep their values until the new ones are there.
 *
 * When a row or column is inserted or deleted, all formulas of the sheet are written again. The
 * formula plugin empties each cell that is written with a formula, and the calculation only
 * starts when the cells in view are loaded again. So all formulas were gone for more than a second.
 */
import {
  ICommandService,
  IUniverInstanceService,
  ObjectMatrix,
  type Workbook,
} from '@univerjs/core'
import { SetRangeValuesMutation, type ISetRangeValuesMutationParams } from '@univerjs/sheets'

import type { UniverRuntime } from './univer-state'

export function installMovedFormulaValues(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const instances = injector.get(IUniverInstanceService)
  return injector.get(ICommandService).beforeCommandExecuted((command, options) => {
    // The formula plugin marks its own writes with this.
    if (command.id !== SetRangeValuesMutation.id || !options?.['fromFormula']) return
    const { unitId, subUnitId, cellValue } = command.params as ISetRangeValuesMutationParams
    const sheet = instances.getUnit<Workbook>(unitId)?.getSheetBySheetId(subUnitId)
    new ObjectMatrix(cellValue ?? {}).forValue((row, column, cell) => {
      // A formula that is typed or pasted into a cell without one is empty until it's calculated.
      const before = sheet?.getCellRaw(row, column)
      if (!cell || cell.v !== null || !(before?.f || before?.si)) return
      delete cell.v
      delete cell.t
    })
  })
}
