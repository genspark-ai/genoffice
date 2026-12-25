/**
 * Formulas follow the names that they use.
 *
 * Univer keeps each parsed formula, with the cells of its names in it. When a name gets
 * other cells, it only parses a formula again that is nothing but this name. So when a row
 * was inserted into the cells of Costs, or Costs was changed in the Name Manager, SUM(Costs)
 * went on with the old cells, also after later changes of their values. And in a workbook
 * that was opened next, SUM(Costs) got the cells that Costs had in the one before.
 */
import { IDefinedNamesService, IFunctionService, LexerTreeBuilder } from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

export function installDefinedNameCacheFix(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const functionService = injector.get(IFunctionService)
  const lexer = injector.get(LexerTreeBuilder)
  const subscription = injector.get(IDefinedNamesService).update$.subscribe(() => {
    // Drops the parsed formulas that contain this text, so all of them.
    functionService.deleteFormulaAstCacheKey('')
    // The lexer keeps them, too, by their text alone, so also for the next workbook. It only
    // empties its caches here, and goes on.
    lexer.dispose()
  })
  return { dispose: () => subscription.unsubscribe() }
}
