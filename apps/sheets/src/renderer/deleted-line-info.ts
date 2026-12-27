/**
 * Univer keeps the heights and the hidden state of deleted rows for the undo in a
 * list without gaps. If only the third of them was hidden, the first one is hidden
 * after the undo. An empty entry for each row that has none keeps the others in
 * their places. The same goes for the widths of deleted columns.
 */
import { ICommandService, IUniverInstanceService, type IRange } from '@univerjs/core'
import {
  getSheetCommandTarget,
  RemoveColByRangeCommand,
  RemoveRowByRangeCommand,
} from '@univerjs/sheets'

import type { UniverRuntime } from './univer-state'

export function installDeletedLineInfo(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  return injector.get(ICommandService).beforeCommandExecuted(({ id, params }) => {
    const rows = id === RemoveRowByRangeCommand.id
    if (!rows && id !== RemoveColByRangeCommand.id) return
    const { range, ...sheet } = params as { range: IRange; unitId: string; subUnitId: string }
    const target = getSheetCommandTarget(injector.get(IUniverInstanceService), sheet)
    if (!target) return
    const info: Record<number, object | undefined> = rows
      ? target.worksheet.getRowManager().getRowData()
      : target.worksheet.getColumnManager().getColumnData()
    const start = rows ? range.startRow : range.startColumn
    let last = rows ? range.endRow : range.endColumn
    while (last > start && !info[last]) last -= 1
    for (let line = start; line < last; line += 1) info[line] ??= {}
  })
}
