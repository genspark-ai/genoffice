/**
 * Formulas follow the names that they use.
 *
 * Univer keeps each parsed formula, with the cells of its names in it. When a name gets
 * other cells, it only parses a formula again that is nothing but this name. So when a row
 * was inserted into the cells of Costs, or Costs was changed in the Name Manager, SUM(Costs)
 * went on with the old cells, also after later changes of their values.
 */
import { ICommandService } from '@univerjs/core'
import { IFunctionService, SetDefinedNameMutation } from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

export function installDefinedNameCacheFix(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const functionService = injector.get(IFunctionService)
  return injector.get(ICommandService).onCommandExecuted(({ id }) => {
    // Drops the parsed formulas that contain this text, so all of them.
    if (id === SetDefinedNameMutation.id) functionService.deleteFormulaAstCacheKey('')
  })
}
