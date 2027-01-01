/**
 * SORT leaves the cells it reads in their order.
 *
 * All formulas that read B2:B4 in one calculation share one array of its cells.
 * Univer 0.25 sorts that array in place, so =SUMPRODUCT(B2:B4,C2:C4) after a
 * =SORT(B2:B4) multiplied the sorted numbers with the unsorted ones.
 */
import {
  ArrayValueObject,
  FUNCTION_NAMES_LOOKUP,
  functionLookup,
  IFunctionService,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

type FunctionCtor = new (name: string) => BaseFunction

/// The same cells in a list of rows of its own. SORT moves rows and changes no cell.
function copyRows(array: BaseValueObject): BaseValueObject {
  if (!array.isArray()) return array
  const rows = (array as ArrayValueObject).getArrayValue()
  return ArrayValueObject.create({
    calculateValueList: [...rows],
    rowCount: rows.length,
    columnCount: (array as ArrayValueObject).getColumnCount(),
    unitId: '',
    sheetId: '',
    row: -1,
    column: -1,
  })
}

export function createSortExecutor(): BaseFunction | null {
  const SortBuiltin = functionLookup.find(
    ([, name]) => name === FUNCTION_NAMES_LOOKUP.SORT,
  )?.[0] as FunctionCtor | undefined
  if (!SortBuiltin) return null

  class SortOfCopy extends SortBuiltin {
    override calculate(...args: BaseValueObject[]): ReturnType<BaseFunction['calculate']> {
      const [array, ...rest] = args
      return array ? super.calculate(copyRows(array), ...rest) : super.calculate(...args)
    }
  }
  return new SortOfCopy(FUNCTION_NAMES_LOOKUP.SORT)
}

export function installSortFix(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const name = FUNCTION_NAMES_LOOKUP.SORT
  const original = functionService.getExecutor(name) ?? undefined
  const executor = createSortExecutor()
  if (!executor) return { dispose() {} }
  functionService.registerExecutors(executor)
  // The builtin functions can be registered after this.
  const timer = setTimeout(() => {
    if (functionService.getExecutor(name) !== executor) {
      functionService.registerExecutors(executor)
    }
  }, 0)
  return {
    dispose() {
      clearTimeout(timer)
      if (original) functionService.registerExecutors(original)
    },
  }
}
