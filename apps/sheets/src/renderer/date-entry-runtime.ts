/**
 * Hooks day-first date entry into Univer's edit write chain: in a day-first
 * region the typed date text is resolved to its serial and region-ordered
 * format before Univer's month-first parser runs (date-entry.ts has the
 * rules). Everything else passes through untouched.
 */
import { AFTER_CELL_EDIT, INumfmtService, SheetInterceptorService } from '@univerjs/sheets'

import { cellWithDayFirstDate } from './date-entry'
import type { UniverRuntime } from './univer-state'

export function installDayFirstDateEntry(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const interceptorService = injector.get(SheetInterceptorService)
  const numfmtService = injector.get(INumfmtService)
  // after the separator canonicalization (100), before Univer's parse (0)
  const afterEdit = interceptorService.writeCellInterceptor.intercept(AFTER_CELL_EDIT, {
    priority: 90,
    handler: (value, context, next) => {
      const pattern = numfmtService.getValue(
        context.unitId,
        context.subUnitId,
        context.row,
        context.col,
      )?.pattern
      return next(cellWithDayFirstDate(value, pattern))
    },
  })
  return {
    dispose() {
      afterEdit()
    },
  }
}
