/**
 * SUM continues with the total of the row before.
 *
 * In a running total (=SUM(B$2:B2), filled down), every row has a range of its own. The engine
 * made an array of its cells for each one, and kept all of them until the end of the calculation.
 * For 9,000 rows, these were 40 million cells and 2.5 GB after every edit.
 */
import { isNullCell } from '@univerjs/core'
import {
  FORMULA_REF_TO_ARRAY_CACHE,
  FUNCTION_NAMES_MATH,
  IFormulaRuntimeService,
  IFunctionService,
  NumberValueObject,
  functionMath,
  type BaseFunction,
  type BaseReferenceObject,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

const { SUM } = FUNCTION_NAMES_MATH

/** Holds the cells of ranges. The engine clears it when a calculation ends. */
const CACHE = FORMULA_REF_TO_ARRAY_CACHE as unknown as {
  get(key: string): BaseValueObject[] | undefined
  set(key: string, totals: BaseValueObject[]): void
}

/** The sum of a range. The totals up to each of its rows stay for the other ranges that start there. */
function sumOf(range: BaseReferenceObject): BaseValueObject {
  const { startRow, endRow, startColumn, endColumn } = range.getRangePosition()
  const place = [range.getUnitId(), range.getSheetId(), startRow, startColumn, endColumn]
  const key = `${SUM}_${place.join('_')}`
  const totals = CACHE.get(key) ?? []
  if (totals.length === 0) CACHE.set(key, totals)

  for (let row = startRow + totals.length; row <= endRow; row += 1) {
    let total = totals.at(-1) ?? NumberValueObject.create(0)
    for (let column = startColumn; column <= endColumn && !total.isError(); column += 1) {
      const cell = range.getCellData(row, column)
      if (!cell || isNullCell(cell)) continue
      const value = range.getCellValueObject(cell)
      if (value.isError()) total = value
      else if (value.isNumber()) total = total.plus(value)
    }
    totals.push(total)
  }
  return totals[endRow - startRow]!
}

export function createSumExecutor(isCycle: () => boolean): BaseFunction | null {
  const Builtin = functionMath.find(([, name]) => name === SUM)?.[0] as
    (new (name: string) => BaseFunction) | undefined
  if (!Builtin) return null

  class SumOfRunningRanges extends Builtin {
    // Gets the ranges themselves instead of arrays with their cells.
    override needsReferenceObject = true

    override calculate(...args: BaseValueObject[]): ReturnType<BaseFunction['calculate']> {
      return super.calculate(...args.map((arg) => this.total(arg)))
    }

    private total(arg: BaseValueObject): BaseValueObject {
      if (!arg.isReferenceObject()) return arg
      const range = arg as unknown as BaseReferenceObject
      // A sheet that doesn't exist: the engine's cache has the cells of this sheet for it.
      if (range.getForcedSheetName() && !range.getForcedSheetId()) {
        return range.toArrayValueObject(false)
      }
      const { startRow, endRow, startColumn } = range.getRangePosition()
      const isOnSheet = startRow >= 0 && startColumn >= 0 && startRow <= endRow
      // In a circular reference, a cell can change after it was added.
      if (range.isMultiArea() || !isOnSheet || isCycle()) return range.toArrayValueObject()
      return sumOf(range)
    }
  }
  return new SumOfRunningRanges(SUM)
}

export function installRunningTotals(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const functionService = injector.get(IFunctionService)
  const runtimeService = injector.get(IFormulaRuntimeService)
  const executor = createSumExecutor(() => runtimeService.isCycleDependency())
  let original: BaseFunction | undefined
  // Not before the builtin functions are there: installSupportedFunctionProbe looks for SUM to
  // find out about that.
  const timer = setTimeout(() => {
    original = functionService.getExecutor(SUM) ?? undefined
    if (original && executor) functionService.registerExecutors(executor)
  }, 0)
  return {
    dispose() {
      clearTimeout(timer)
      if (original) functionService.registerExecutors(original)
    },
  }
}
