/**
 * TODAY, EDATE and EOMONTH as in Excel.
 *
 * Univer's TODAY takes the UTC date, although its NOW takes the local time. So
 * TODAY is still yesterday in China until 8:00, and already tomorrow in New
 * York from 19:00 on.
 *
 * Its EDATE goes past the end of a shorter month: one month after 31 January
 * is 3 March. Excel stops at 28 February. For a negative number of months with
 * a fraction, EDATE and EOMONTH round down, where Excel cuts the fraction off.
 */
import {
  BaseFunction,
  excelDateSerial,
  FUNCTION_NAMES_DATE,
  functionDate,
  IFunctionService,
  NumberValueObject,
  type ArrayValueObject,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

type Result = ReturnType<BaseFunction['calculate']>
type Builtin = new (name: string) => BaseFunction

const builtin = (name: string): Builtin | undefined =>
  functionDate.find(([, builtinName]) => builtinName === name)?.[0] as Builtin | undefined

/// The day of the month of a serial number. Excel has a 29 February 1900, so the
/// days before it (1 to 59) are counted from one day later.
function dayOfMonth(serial: number): number {
  const start = Date.UTC(1899, 11, serial < 60 ? 31 : 30)
  return new Date(start + Math.floor(serial) * 86_400_000).getUTCDate()
}

type Change = Parameters<BaseValueObject['mapValue']>[0]

function changeEach(value: BaseValueObject, change: Change): BaseValueObject {
  return value.isArray() ? value.mapValue(change) : change(value, 0, 0)
}

function wholeMonths(months: BaseValueObject): BaseValueObject {
  return changeEach(months, (value) =>
    value.isNumber() ? NumberValueObject.create(Math.trunc(Number(value.getValue()))) : value,
  )
}

/// The cell of an argument that belongs to a cell of the result. A single row or
/// column counts for all of them.
function argumentAt(argument: BaseValueObject, row: number, column: number): BaseValueObject {
  if (!argument.isArray()) return argument
  const array = argument as ArrayValueObject
  return (
    array.get(array.getRowCount() === 1 ? 0 : row, array.getColumnCount() === 1 ? 0 : column) ??
    argument
  )
}

export function createDateFunctions(): BaseFunction[] {
  const Today = builtin(FUNCTION_NAMES_DATE.TODAY)
  const Edate = builtin(FUNCTION_NAMES_DATE.EDATE)
  const Eomonth = builtin(FUNCTION_NAMES_DATE.EOMONTH)
  if (!Today || !Edate || !Eomonth) return []

  class LocalToday extends Today {
    override calculate(): Result {
      const now = new Date()
      const date = new Date(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()))
      const utc = super.calculate() as NumberValueObject
      return NumberValueObject.create(excelDateSerial(date), utc.getPattern())
    }
  }

  class EdateWithinMonth extends Edate {
    override calculate(start: BaseValueObject, months: BaseValueObject): Result {
      const result = super.calculate(start, wholeMonths(months)) as BaseValueObject
      return changeEach(result, (value, row, column) => {
        const from = argumentAt(start, row, column)
        if (!value.isNumber() || !from.isNumber()) return value
        const serial = Number(value.getValue())
        const day = dayOfMonth(serial)
        // Only a day that the month doesn't have ends up on an earlier one.
        if (day >= dayOfMonth(Number(from.getValue()))) return value
        return NumberValueObject.create(serial - day, value.getPattern())
      })
    }
  }

  class EomonthOfWholeMonths extends Eomonth {
    override calculate(start: BaseValueObject, months: BaseValueObject): Result {
      return super.calculate(start, wholeMonths(months))
    }
  }

  return [
    new LocalToday(FUNCTION_NAMES_DATE.TODAY),
    new EdateWithinMonth(FUNCTION_NAMES_DATE.EDATE),
    new EomonthOfWholeMonths(FUNCTION_NAMES_DATE.EOMONTH),
  ]
}

export function installDateFunctions(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const executors = createDateFunctions()
  const originals = executors.map((executor) => functionService.getExecutor(executor.name))
  functionService.registerExecutors(...executors)
  // The builtin functions can be registered after this.
  const timer = setTimeout(() => {
    const stale = executors.filter(
      (executor) => functionService.getExecutor(executor.name) !== executor,
    )
    if (stale.length > 0) functionService.registerExecutors(...stale)
  }, 0)
  return {
    dispose() {
      clearTimeout(timer)
      for (const original of originals) {
        if (original) functionService.registerExecutors(original)
      }
    },
  }
}
