/**
 * DB for the last period when the first year isn't a whole one.
 *
 * With 7 months in the first year, the other 5 come after the last full year. A
 * life of 6 years then has 7 periods. Univer 0.25 turns down every period after
 * the life, so the last row of such a table was #NUM!.
 *
 * The builtin keeps the argument checks and all other periods. Univer 1.7 has
 * the last period too.
 */
import {
  ErrorType,
  FUNCTION_NAMES_FINANCIAL,
  IFunctionService,
  NumberValueObject,
  functionFinancial,
  type ArrayValueObject,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

type FunctionCtor = new (name: string) => BaseFunction

type DbNumbers = [cost: number, salvage: number, life: number, period: number, month: number]

/// The amount for the last period, or null for every other period. Excel's help
/// describes it for whole years and months, so a life of 6.5 years has none.
function lastPeriodAmount(...[cost, salvage, life, period, month]: DbNumbers): number | null {
  if (!Number.isInteger(life) || !Number.isInteger(month) || period !== life + 1) return null
  if (life < 1 || month < 1 || month > 11 || salvage < 0 || salvage > cost) return null
  const rate = Number((1 - (salvage / cost) ** (1 / life)).toFixed(3))
  const left = (cost - (cost * rate * month) / 12) * (1 - rate) ** (life - 1)
  const amount = (left * rate * (12 - month)) / 12
  return Number.isFinite(amount) ? amount : null
}

/// The number an argument has for one cell of the result. A single value, row or
/// column counts for all of them, like in the builtin.
function numberAt(argument: BaseValueObject, row: number, column: number): number {
  let cell: BaseValueObject | null = argument
  if (argument.isArray()) {
    const array = argument as ArrayValueObject
    cell = array.getRealValue(
      array.getRowCount() === 1 ? 0 : row,
      array.getColumnCount() === 1 ? 0 : column,
    )
  }
  return Number(cell?.convertToNumberObjectValue().getValue())
}

export function createDbExecutor(): BaseFunction | null {
  const DbBuiltin = functionFinancial.find(
    ([, name]) => name === FUNCTION_NAMES_FINANCIAL.DB,
  )?.[0] as FunctionCtor | undefined
  if (!DbBuiltin) return null

  class DbWithLastPeriod extends DbBuiltin {
    override calculate(...args: BaseValueObject[]): BaseValueObject {
      const builtin = (...values: BaseValueObject[]): BaseValueObject =>
        super.calculate(...values) as BaseValueObject
      const result = builtin(...args)
      if (args.length < 5) return result

      const complete = (value: BaseValueObject, row: number, column: number): BaseValueObject => {
        if (value.getValue() !== ErrorType.NUM) return value
        const numbers = args.map((argument) => numberAt(argument, row, column)) as DbNumbers
        const amount = lastPeriodAmount(...numbers)
        if (amount === null) return value
        // The builtin gives the first cell the currency format of the language.
        const one = NumberValueObject.create(1)
        const format =
          row === 0 && column === 0 ? builtin(one, one, one, one).getPattern() : undefined
        return NumberValueObject.create(amount, format)
      }
      return result.isArray()
        ? (result as ArrayValueObject).mapValue(complete)
        : complete(result, 0, 0)
    }
  }
  return new DbWithLastPeriod(FUNCTION_NAMES_FINANCIAL.DB)
}

export function installDbFix(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const name = FUNCTION_NAMES_FINANCIAL.DB
  const original = functionService.getExecutor(name) ?? undefined
  const executor = createDbExecutor()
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
