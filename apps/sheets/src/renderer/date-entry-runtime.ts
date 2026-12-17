/**
 * Hooks regional date entry into Univer's edit write chain, before Univer's
 * English, month-first parser runs: names in the UI language are read first
 * (local-date-entry.ts), then in a day-first region the date text is resolved
 * to its serial and region-ordered format (date-entry.ts). Everything else
 * passes through untouched.
 */
import { AFTER_CELL_EDIT, INumfmtService, SheetInterceptorService } from '@univerjs/sheets'

import { cellWithDayFirstDate } from './date-entry'
import { cellWithLocalDateNames } from './local-date-entry'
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
      return next(cellWithDayFirstDate(cellWithLocalDateNames(value, pattern), pattern))
    },
  })
  return {
    dispose() {
      afterEdit()
    },
  }
}
