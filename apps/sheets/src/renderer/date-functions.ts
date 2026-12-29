/**
 * TODAY, YEAR, MONTH, DAY, EDATE, EOMONTH, WORKDAY and NETWORKDAYS.INTL as in Excel.
 *
 * Univer's TODAY takes the UTC date, although its NOW takes the local time. So
 * TODAY is still yesterday in China until 8:00, and already tomorrow in New
 * York from 19:00 on.
 *
 * Its YEAR, MONTH and DAY only take a text like 2026-01-31, and 2026/1/31 is
 * midnight in local time for them, of which they take the UTC date. So it was
 * 30 January in China and in most of Europe. EDATE took no text at all. And a
 * time without a date was on 31 December, where Excel says 0 January: with 8
 * hours in A1, =DAY(A1)*24+HOUR(A1) was 752.
 *
 * Its EDATE goes past the end of a shorter month: one month after 31 January
 * is 3 March. Excel stops at 28 February. For a negative number of months with
 * a fraction, EDATE and EOMONTH round down, where Excel cuts the fraction off.
 *
 * Its WORKDAY.INTL doesn't read the cells it gets, so =WORKDAY.INTL(A1,B1) was 0.
 * And an empty weekend, which is needed to give the holidays, was #NUM! in it and in
 * NETWORKDAYS.INTL. WORKDAY and WORKDAY.INTL go on from day to day without an end: a
 * customer number in the cell of the days froze the window.
 */
import {
  BaseFunction,
  ErrorType,
  ErrorValueObject,
  excelDateSerial,
  FUNCTION_NAMES_DATE,
  functionDate,
  IFunctionService,
  NullValueObject,
  NumberValueObject,
  StringValueObject,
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

/// Days or months without their fraction. A text is the number or the date that
/// it is in a calculation.
function whole(argument: BaseValueObject, round: (value: number) => number): BaseValueObject {
  return changeEach(argument, (value) => {
    const number = value.isString() ? value.convertToNumberObjectValue() : value
    return number.isNumber() ? NumberValueObject.create(round(Number(number.getValue()))) : number
  })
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

/// 31 December 9999
const LAST_DAY = 2_958_465

/// The cell of a range with only one.
function onlyCell(argument: BaseValueObject): BaseValueObject {
  if (!argument.isArray()) return argument
  const array = argument as ArrayValueObject
  if (array.getRowCount() > 1 || array.getColumnCount() > 1) return argument
  return array.get(0, 0) ?? NullValueObject.create()
}

/// Without a weekend it is Saturday and Sunday. As a text it has a 0 or 1 for each day,
/// and nothing else.
function weekendAsInExcel(weekend: BaseValueObject): BaseValueObject {
  if (weekend.isNull()) return NumberValueObject.create(1)
  return changeEach(weekend, (value) =>
    value.isString() && !/^[01]{7}$/.test(String(value.getValue()))
      ? StringValueObject.create('')
      : value,
  )
}

function createWorkdayFunctions(): BaseFunction[] {
  const { NETWORKDAYS_INTL, WORKDAY, WORKDAY_INTL } = FUNCTION_NAMES_DATE
  const workdays = [WORKDAY, WORKDAY_INTL].flatMap((name) => {
    const Workday = builtin(name)
    if (!Workday) return []
    class WorkdayUntil9999 extends Workday {
      override calculate(...args: BaseValueObject[]): Result {
        const [start, days, ...others] = args
        if (!start || !days) return super.calculate(...args)
        if (name === WORKDAY_INTL && others[0]) others[0] = weekendAsInExcel(others[0])
        // Half a day back is one day back.
        const count = whole(onlyCell(days), Math.floor)
        const isTooLate = Number(count.getValue()) > LAST_DAY
        // Without any days, the builtin only checks the other arguments.
        const end = super.calculate(
          onlyCell(start),
          isTooLate ? NumberValueObject.create(0) : count,
          ...others,
        )
        return changeEach(end as BaseValueObject, (day) =>
          !day.isError() && (isTooLate || Number(day.getValue()) > LAST_DAY)
            ? ErrorValueObject.create(ErrorType.NUM)
            : day,
        )
      }
    }
    return new WorkdayUntil9999(name)
  })

  const Networkdays = builtin(NETWORKDAYS_INTL)
  if (!Networkdays) return workdays
  class NetworkdaysWithWeekend extends Networkdays {
    override calculate(...args: BaseValueObject[]): Result {
      if (args[2]) args[2] = weekendAsInExcel(args[2])
      return super.calculate(...args)
    }
  }
  return [...workdays, new NetworkdaysWithWeekend(NETWORKDAYS_INTL)]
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

  const { YEAR, MONTH, DAY } = FUNCTION_NAMES_DATE
  const parts = [YEAR, MONTH, DAY].flatMap((name) => {
    const Part = builtin(name)
    if (!Part) return []
    class PartOfDay extends Part {
      override calculate(date: BaseValueObject): Result {
        return super.calculate(whole(date, Math.floor))
      }
    }
    return new PartOfDay(name)
  })

  class EdateWithinMonth extends Edate {
    override calculate(start: BaseValueObject, months: BaseValueObject): Result {
      const date = whole(start, Math.floor)
      const result = super.calculate(date, whole(months, Math.trunc)) as BaseValueObject
      return changeEach(result, (value, row, column) => {
        const from = argumentAt(date, row, column)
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
      return super.calculate(start, whole(months, Math.trunc))
    }
  }

  return [
    new LocalToday(FUNCTION_NAMES_DATE.TODAY),
    ...parts,
    new EdateWithinMonth(FUNCTION_NAMES_DATE.EDATE),
    new EomonthOfWholeMonths(FUNCTION_NAMES_DATE.EOMONTH),
    ...createWorkdayFunctions(),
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
