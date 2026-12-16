/// In the formula worker, Univer's sync replays a cell write and its formula
/// bookkeeping in the opposite order to the page. On the page, a value write
/// carrying formulas (`sheet.mutation.set-range-values`) first runs a
/// `fromFormula` write that clears each formula cell's value (`v: null`), then
/// sets the cells, cached values included. The worker receives the value
/// write first and the clear second, so every cached formula value the file
/// brought is erased there, and an engine that trusts cached values computes
/// from blanks (a running SUM over them read 1.0009 instead of 3506.5).
///
/// The worker therefore keeps, in a synced clear, the value of every cell
/// whose preceding synced write set one. A cell given a formula without a
/// value is still cleared: its old value is stale.
import { ICommandService, type ICellData, type IObjectMatrixPrimitiveType } from '@univerjs/core'

import type { UniverRuntime } from './univer-state'

const SET_RANGE_VALUES = 'sheet.mutation.set-range-values'

type CellValues = IObjectMatrixPrimitiveType<ICellData | null | undefined>

interface SyncOptions {
  fromSync?: boolean
  fromFormula?: boolean
}

const hasValue = (cell: ICellData | null | undefined): boolean =>
  cell?.v !== undefined && cell.v !== null

/// Removes, in place, the value clears `clear` holds for cells `written` gave
/// a value. Exported for tests.
export function keepWrittenValues(written: CellValues, clear: CellValues): void {
  for (const [row, columns] of Object.entries(clear)) {
    const writtenRow = written[Number(row)]
    if (!writtenRow || !columns) continue
    for (const [column, cell] of Object.entries(columns) as [
      string,
      ICellData | null | undefined,
    ][]) {
      if (!cell || !hasValue(writtenRow[Number(column)])) continue
      delete cell.v
      delete cell.t
    }
  }
}

export function installSyncedValueOrderFix(runtime: UniverRuntime): { dispose(): void } {
  const commandService = runtime.univer.__getInjector().get(ICommandService)
  let lastWrite: { unitId: string; subUnitId: string; cellValue: CellValues } | null = null
  return commandService.beforeCommandExecuted((command, options) => {
    if (command.id !== SET_RANGE_VALUES) return
    const sync = options as SyncOptions | undefined
    if (!sync?.fromSync) return
    const params = command.params as { unitId: string; subUnitId: string; cellValue?: CellValues }
    if (!params.cellValue) return
    if (!sync.fromFormula) {
      lastWrite = {
        unitId: params.unitId,
        subUnitId: params.subUnitId,
        cellValue: params.cellValue,
      }
      return
    }
    if (lastWrite?.unitId === params.unitId && lastWrite.subUnitId === params.subUnitId) {
      keepWrittenValues(lastWrite.cellValue, params.cellValue)
    }
    lastWrite = null
  })
}
