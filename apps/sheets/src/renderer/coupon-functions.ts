/**
 * Coupon functions for bonds that mature on one of the last days of a month.
 *
 * Univer moves the maturity to the year of the settlement and steps back from
 * one coupon to the next. A short month on the way changes the day for good.
 * A bond from 30 January has a coupon on 31 July, because 30 April is the last
 * day of its month. One from 30 August has a coupon on 2 March, and one from
 * 29 February on 1 March.
 *
 * Here every coupon date is counted from the maturity. If that is the last day
 * of its month, the coupons are too. Otherwise they have the same day, or the
 * last one if the month is too short for it.
 *
 * The builtins keep the argument checks.
 */
import {
  FUNCTION_NAMES_DATE,
  FUNCTION_NAMES_FINANCIAL,
  IFunctionService,
  NumberValueObject,
  excelDateSerial,
  functionDate,
  functionFinancial,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'
import { dateOf, scalar } from './yearfrac-function'

type FunctionCtor = new (name: string) => BaseFunction

const daysInMonth = (year: number, month: number): number =>
  new Date(Date.UTC(year, month + 1, 0)).getUTCDate()

export const isMonthEnd = (date: Date): boolean =>
  date.getUTCDate() === daysInMonth(date.getUTCFullYear(), date.getUTCMonth())

const isFebruaryEnd = (date: Date): boolean => date.getUTCMonth() === 1 && isMonthEnd(date)

const monthsBetween = (from: Date, to: Date): number =>
  (to.getUTCFullYear() - from.getUTCFullYear()) * 12 + to.getUTCMonth() - from.getUTCMonth()

export interface Coupons {
  /// The last coupon date on or before the settlement.
  previous: number
  /// The first coupon date after the settlement.
  next: number
  /// How many coupons are still to come, the one at the maturity included.
  count: number
}

/// The same day some months earlier, or the last one if the month is too short.
export function monthsBefore(serial: number, months: number, toMonthEnd = false): number {
  const from = dateOf(serial)
  const date = new Date(Date.UTC(from.getUTCFullYear(), from.getUTCMonth() - months, 1))
  const days = daysInMonth(date.getUTCFullYear(), date.getUTCMonth())
  date.setUTCDate(toMonthEnd ? days : Math.min(from.getUTCDate(), days))
  return excelDateSerial(date)
}

export function couponsAround(settlement: number, maturity: number, frequency: number): Coupons {
  const last = dateOf(maturity)
  const step = 12 / frequency
  const couponDate = (stepsBack: number): number =>
    monthsBefore(maturity, stepsBack * step, isMonthEnd(last))
  let count = Math.floor(monthsBetween(dateOf(settlement), last) / step)
  if (couponDate(count) > settlement) count += 1
  return { previous: couponDate(count), next: couponDate(count - 1), count }
}

/// COUPDAYS with basis 1. Here Excel does step back from one coupon to the
/// next, so a short month on the way changes the day for good. It counts the
/// days of the period for a bond that matures on the last of these dates after
/// the settlement.
function actualPeriodDays(settlement: number, maturity: number, frequency: number): number {
  let last = maturity
  let earlier = monthsBefore(last, 12 / frequency)
  while (earlier > settlement) {
    last = earlier
    earlier = monthsBefore(last, 12 / frequency)
  }
  const { previous, next } = couponsAround(settlement, last, frequency)
  return next - previous
}

/// Days between two dates when every month has 30. The European count takes a
/// 31st as the 30th. The US one also does that with the end of February, but
/// with the second date only if the first one was moved too. For a whole coupon
/// period Excel moves both.
export function days360(from: number, to: number, method: 'european' | 'us' | 'period'): number {
  const start = dateOf(from)
  const end = dateOf(to)
  let startDay = start.getUTCDate()
  let endDay = end.getUTCDate()
  if (method === 'european') {
    endDay = Math.min(endDay, 30)
  } else {
    const both = method === 'period'
    if (isFebruaryEnd(end) && (both || isFebruaryEnd(start))) endDay = 30
    if (endDay === 31 && (both || startDay >= 30)) endDay = 30
    if (isFebruaryEnd(start)) startDay = 30
  }
  return monthsBetween(start, end) * 30 + endDay - Math.min(startDay, 30)
}

interface Bond {
  settlement: number
  maturity: number
  frequency: number
  basis: number
}

/// Null keeps the result of the builtin.
type Calculation = (coupons: Coupons, bond: Bond) => number | null

const daysSinceCoupon: Calculation = ({ previous }, { settlement, basis }) => {
  if (basis === 0) return days360(previous, settlement, 'us')
  return basis === 4 ? days360(previous, settlement, 'european') : settlement - previous
}

const daysToCoupon: Calculation = ({ previous, next }, { settlement, basis }) => {
  // With the US count both parts add up to the whole period.
  if (basis === 0) {
    return days360(previous, next, 'period') - days360(previous, settlement, 'us')
  }
  return basis === 4 ? days360(settlement, next, 'european') : next - settlement
}

const calculations: [name: string, calculate: Calculation][] = [
  [FUNCTION_NAMES_FINANCIAL.COUPPCD, ({ previous }) => previous],
  [FUNCTION_NAMES_FINANCIAL.COUPNCD, ({ next }) => next],
  [FUNCTION_NAMES_FINANCIAL.COUPNUM, ({ count }) => count],
  [
    FUNCTION_NAMES_FINANCIAL.COUPDAYS,
    (_coupons, { settlement, maturity, frequency, basis }) =>
      basis === 1 ? actualPeriodDays(settlement, maturity, frequency) : null,
  ],
  [FUNCTION_NAMES_FINANCIAL.COUPDAYBS, daysSinceCoupon],
  [FUNCTION_NAMES_FINANCIAL.COUPDAYSNC, daysToCoupon],
]

export function builtinOf(
  functions: readonly (readonly unknown[])[],
  name: string,
): FunctionCtor | undefined {
  return functions.find(([, builtinName]) => builtinName === name)?.[0] as FunctionCtor | undefined
}

const DaysBuiltin = builtinOf(functionDate, FUNCTION_NAMES_DATE.DAYS)
const daysFunction = DaysBuiltin && new DaysBuiltin(FUNCTION_NAMES_DATE.DAYS)

/// DAYS since serial 0 reads a date like the builtins do, date text included.
export function serialOf(date: BaseValueObject): number {
  const days = daysFunction?.calculate(scalar(date), NumberValueObject.create(0))
  return Number((days as BaseValueObject | undefined)?.getValue())
}

export function createCouponExecutors(): BaseFunction[] {
  return calculations.flatMap(([name, calculate]) => {
    const Builtin = builtinOf(functionFinancial, name)
    if (!Builtin) return []
    class CouponFunction extends Builtin {
      override calculate(...args: BaseValueObject[]): BaseValueObject {
        const result = super.calculate(...args) as BaseValueObject
        if (result.isError()) return result
        const [settlement, maturity, frequency, basis] = args as [
          BaseValueObject,
          BaseValueObject,
          BaseValueObject,
          BaseValueObject?,
        ]
        const bond: Bond = {
          settlement: serialOf(settlement),
          maturity: serialOf(maturity),
          frequency: Math.floor(Number(scalar(frequency).getValue())),
          basis: basis ? Math.floor(Number(scalar(basis).getValue())) : 0,
        }
        const days = calculate(couponsAround(bond.settlement, bond.maturity, bond.frequency), bond)
        return days === null ? result : NumberValueObject.create(days)
      }
    }
    return [new CouponFunction(name)]
  })
}

export function installCouponFix(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const executors = createCouponExecutors()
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
