/**
 * LOOKUP with a two-dimensional lookup_vector and a result_vector.
 *
 * Excel reduces a 2-D lookup_vector to a vector — the first column when the
 * range is taller than it is wide, the first row otherwise — and still takes
 * the answer from result_vector. Univer's Lookup leaves the vector form as
 * soon as the lookup range has more than one row AND more than one column,
 * and its array form ignores result_vector completely: it searches the first
 * column and answers from the LAST column of the range.
 *
 * A workbook that hit this asks `LOOKUP(M5, List!A2:C232, List!E2:E232)` for
 * a profession's skill points: column C of the lookup range is empty, so the
 * cell showed 0 where Excel shows 220, and every dependent cell (the
 * profession label and the remaining-points line) inherited that 0.
 *
 * The fix is the reduction Excel performs: slice the lookup range down to its
 * first column/row and hand the pair to the builtin vector path, which keeps
 * the binary search, the #N/A verdict and the result_vector alignment exactly
 * as they are. Shapes that still disagree afterwards keep the builtin answer
 * rather than inventing a rule for them.
 */
import {
  FUNCTION_NAMES_LOOKUP,
  IFunctionService,
  functionLookup,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import { takesLastMatch } from './last-match'
import type { UniverRuntime } from './univer-state'

type FunctionCtor = new (name: string) => BaseFunction

/// The array surface a value object exposes at runtime (the public base class
/// types only the scalar side).
interface ArrayLikeValue extends BaseValueObject {
  isArray(): boolean
  getRowCount(): number
  getColumnCount(): number
  slice(row: number[] | undefined, column?: number[] | undefined): BaseValueObject | undefined
}

/// One vector out of an array: the first column when it is taller than wide,
/// the first row otherwise — the same shape rule the builtin array form uses.
function firstVector(value: BaseValueObject): BaseValueObject | undefined {
  const array = value as ArrayLikeValue
  const rows = array.getRowCount()
  const columns = array.getColumnCount()
  if (rows <= 1 && columns <= 1) return undefined
  return rows >= columns ? array.slice(undefined, [0, 1]) : array.slice([0, 1])
}

function dimensions(value: BaseValueObject): { rows: number; columns: number } {
  const array = value as ArrayLikeValue
  return { rows: array.getRowCount(), columns: array.getColumnCount() }
}

export function createLookupExecutor(): BaseFunction | null {
  const LookupBuiltin = functionLookup.find(
    ([, name]) => name === FUNCTION_NAMES_LOOKUP.LOOKUP,
  )?.[0] as FunctionCtor | undefined
  if (!LookupBuiltin) return null

  class LookupWithArrayVector extends takesLastMatch(LookupBuiltin) {
    calculate(
      lookupValue: BaseValueObject,
      lookupVectorOrArray: BaseValueObject,
      resultVector?: BaseValueObject,
    ): BaseValueObject {
      // The builtin's declared signature has no optional third argument even
      // though its body treats a missing one as "no result_vector".
      const builtin = (vector: BaseValueObject, result?: BaseValueObject): BaseValueObject =>
        result === undefined
          ? (super.calculate(lookupValue, vector) as BaseValueObject)
          : (super.calculate(lookupValue, vector, result) as BaseValueObject)

      // Errors, a missing result_vector and single-row/column ranges are the
      // builtin's own territory.
      if (
        resultVector === undefined ||
        resultVector.isError() ||
        lookupVectorOrArray.isError() ||
        !(lookupVectorOrArray as ArrayLikeValue).isArray()
      ) {
        return builtin(lookupVectorOrArray, resultVector)
      }
      const lookup = dimensions(lookupVectorOrArray)
      if (lookup.rows <= 1 || lookup.columns <= 1) {
        return builtin(lookupVectorOrArray, resultVector)
      }
      const lookupVector = firstVector(lookupVectorOrArray)
      // The executor's compatibility pass has already widened the result
      // range to the lookup range's shape; its first column/row is the one the
      // author named.
      const result = firstVector(resultVector)
      if (lookupVector === undefined || result === undefined) {
        return builtin(lookupVectorOrArray, resultVector)
      }
      const lookupSize = dimensions(lookupVector)
      const resultSize = dimensions(result)
      if (lookupSize.rows !== resultSize.rows || lookupSize.columns !== resultSize.columns) {
        return builtin(lookupVectorOrArray, resultVector)
      }
      return builtin(lookupVector, result)
    }
  }

  return new LookupWithArrayVector(FUNCTION_NAMES_LOOKUP.LOOKUP)
}

export function installLookupArrayVectorFix(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const name = FUNCTION_NAMES_LOOKUP.LOOKUP
  const original = functionService.getExecutor(name) ?? undefined
  const executor = createLookupExecutor()
  if (!executor) return { dispose() {} }
  functionService.registerExecutors(executor)
  // The builtins land in the registry a tick after the plugin registers, so a
  // registration made now can be overwritten by them.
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
