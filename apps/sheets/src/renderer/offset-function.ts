/**
 * OFFSET with a fraction, as in Excel.
 *
 * Excel cuts the fraction off, so OFFSET(A1,0,0,2.5,1) has two rows. Univer 0.25
 * counts with it and makes a range that ends inside of a row, which throws an error
 * when its cells are read. =AVERAGE(OFFSET(A1,0,0,COUNT(A:A)/2,1)) is such a formula
 * if the count is odd.
 *
 * A height or width below 1 is one row or column. Only 0 is #REF!.
 */
import {
  FUNCTION_NAMES_LOOKUP,
  functionLookup,
  IFunctionService,
  NumberValueObject,
  type BaseFunction,
  type BaseValueObject,
  type FunctionVariantType,
} from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

type FunctionCtor = new (name: string) => BaseFunction

const size = (value: number): number => Math.trunc(value) || Math.sign(value)

/// OFFSET gets references as they are, so an argument can still be a cell.
function changeNumbers(
  argument: FunctionVariantType,
  change: (value: number) => number,
): BaseValueObject {
  const value = argument.isReferenceObject()
    ? (argument as { toArrayValueObject(): BaseValueObject }).toArrayValueObject()
    : (argument as BaseValueObject)
  const changed = (cell: BaseValueObject): BaseValueObject => {
    const number = cell.isString() ? cell.convertToNumberObjectValue() : cell
    return number.isNumber() ? NumberValueObject.create(change(Number(number.getValue()))) : number
  }
  return value.isArray() ? value.mapValue(changed) : changed(value)
}

export function createOffsetExecutor(): BaseFunction | null {
  const OffsetBuiltin = functionLookup.find(
    ([, name]) => name === FUNCTION_NAMES_LOOKUP.OFFSET,
  )?.[0] as FunctionCtor | undefined
  if (!OffsetBuiltin) return null

  class OffsetOfWholeCells extends OffsetBuiltin {
    override calculate(...args: BaseValueObject[]): ReturnType<BaseFunction['calculate']> {
      const [reference, rows, columns, ...sizes] = args
      if (!reference || !rows || !columns) return super.calculate(...args)
      return super.calculate(
        reference,
        changeNumbers(rows, Math.trunc),
        changeNumbers(columns, Math.trunc),
        ...sizes.map((argument) => changeNumbers(argument, size)),
      )
    }
  }
  return new OffsetOfWholeCells(FUNCTION_NAMES_LOOKUP.OFFSET)
}

export function installOffsetFix(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const name = FUNCTION_NAMES_LOOKUP.OFFSET
  const original = functionService.getExecutor(name) ?? undefined
  const executor = createOffsetExecutor()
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
