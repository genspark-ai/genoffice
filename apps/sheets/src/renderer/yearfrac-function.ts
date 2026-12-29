/**
 * YEARFRAC with basis 1 (actual/actual) over at most one year.
 *
 * Univer divides the days by the average length of every calendar year the
 * dates touch, so 1 January 2023 to 1 January 2024 is 365 / 365.5 = 0.9986 and
 * INT() of it is 0 full years. OpenFormula 1.2 (4.11.7.7) averages only spans
 * longer than a year. A shorter one has a single year length: 366 days when a
 * 29 February falls in it, 365 otherwise.
 *
 * The builtin keeps the argument checks, the day count and all other cases:
 * dates in the same calendar year already have one year length, and longer
 * spans are averaged there too.
 */
import {
  FUNCTION_NAMES_DATE,
  IFunctionService,
  NumberValueObject,
  excelDateSerial,
  functionDate,
  type ArrayValueObject,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

type FunctionCtor = new (name: string) => BaseFunction

const DAY_MS = 86_400_000

const isLeapYear = (year: number): boolean => new Date(Date.UTC(year, 1, 29)).getUTCMonth() === 1

/// Calendar date of a whole 1900-system serial. Serials below 60 sit one day later
/// because Excel counts a 29 February 1900 that never existed.
export function dateOf(serial: number): Date {
  return new Date(Date.UTC(1899, 11, serial < 60 ? 31 : 30) + serial * DAY_MS)
}

/// Days in the year for two dates in consecutive calendar years that are at
/// most one year apart; null for every other pair.
export function singleYearLength(from: number, to: number): 365 | 366 | null {
  const start = dateOf(from)
  const end = dateOf(to)
  const year = start.getUTCFullYear()
  if (end.getUTCFullYear() !== year + 1) return null
  const months = end.getUTCMonth() - start.getUTCMonth()
  if (months > 0 || (months === 0 && end.getUTCDate() > start.getUTCDate())) return null
  const hasLeapDay = [year, year + 1].some((candidate) => {
    if (!isLeapYear(candidate)) return false
    const leapDay = excelDateSerial(new Date(Date.UTC(candidate, 1, 29)))
    return from <= leapDay && leapDay <= to
  })
  return hasLeapDay ? 366 : 365
}

export function scalar(value: BaseValueObject): BaseValueObject {
  return value.isArray() ? (value as ArrayValueObject).getFirstCell() : value
}

export function createYearfracExecutor(): BaseFunction | null {
  const YearfracBuiltin = functionDate.find(
    ([, name]) => name === FUNCTION_NAMES_DATE.YEARFRAC,
  )?.[0] as FunctionCtor | undefined
  if (!YearfracBuiltin) return null

  class YearfracWithinYear extends YearfracBuiltin {
    override calculate(
      startDate: BaseValueObject,
      endDate: BaseValueObject,
      basis?: BaseValueObject,
    ): BaseValueObject {
      const builtin = (...args: BaseValueObject[]): BaseValueObject =>
        super.calculate(...args) as BaseValueObject
      const result = basis ? builtin(startDate, endDate, basis) : builtin(startDate, endDate)
      if (!basis || result.isError()) return result
      if (Math.floor(Number(scalar(basis).getValue())) !== 1) return result

      // Basis 3 is days / 365, so counting from serial 0 reads a date the way
      // the builtin does, date text included.
      const zero = NumberValueObject.create(0)
      const actual365 = NumberValueObject.create(3)
      const serials = [startDate, endDate].map((date) =>
        // The nudge undoes the rounding of / 365 * 365 before the time is cut off.
        Math.floor(Number(builtin(zero, date, actual365).getValue()) * 365 + 1e-6),
      )
      const from = Math.min(...serials)
      const to = Math.max(...serials)
      const yearDays = singleYearLength(from, to)
      return yearDays === null ? result : NumberValueObject.create((to - from) / yearDays)
    }
  }

  return new YearfracWithinYear(FUNCTION_NAMES_DATE.YEARFRAC)
}

export function installYearfracFix(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const name = FUNCTION_NAMES_DATE.YEARFRAC
  const original = functionService.getExecutor(name) ?? undefined
  const executor = createYearfracExecutor()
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
