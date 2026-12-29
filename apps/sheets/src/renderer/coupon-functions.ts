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

const isMonthEnd = (date: Date): boolean =>
  date.getUTCDate() === daysInMonth(date.getUTCFullYear(), date.getUTCMonth())

const isFebruaryEnd = (date: Date): boolean => date.getUTCMonth() === 1 && isMonthEnd(date)

const monthsBetween = (from: Date, to: Date): number =>
  (to.getUTCFullYear() - from.getUTCFullYear()) * 12 + to.getUTCMonth() - from.getUTCMonth()

interface Coupons {
  /// The last coupon date on or before the settlement.
  previous: number
  /// The first coupon date after the settlement.
  next: number
  /// How many coupons are still to come, the one at the maturity included.
  count: number
}

export function couponsAround(settlement: number, maturity: number, frequency: number): Coupons {
  const last = dateOf(maturity)
  const step = 12 / frequency
  const couponDate = (stepsBack: number): number => {
    const date = new Date(Date.UTC(last.getUTCFullYear(), last.getUTCMonth() - stepsBack * step, 1))
    const days = daysInMonth(date.getUTCFullYear(), date.getUTCMonth())
    date.setUTCDate(isMonthEnd(last) ? days : Math.min(last.getUTCDate(), days))
    return excelDateSerial(date)
  }
  let count = Math.floor(monthsBetween(dateOf(settlement), last) / step)
  if (couponDate(count) > settlement) count += 1
  return { previous: couponDate(count), next: couponDate(count - 1), count }
}

/// Days between two dates when every month has 30. The European count takes a
/// 31st as the 30th. The US one also does that with the end of February, but
/// with the second date only if the first one was moved too. For a whole coupon
/// period Excel moves both.
function days360(from: number, to: number, method: 'european' | 'us' | 'period'): number {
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

/// Null keeps the result of the builtin.
type Calculation = (settlement: number, coupons: Coupons, basis: number) => number | null

const daysSinceCoupon: Calculation = (settlement, { previous }, basis) => {
  if (basis === 0) return days360(previous, settlement, 'us')
  return basis === 4 ? days360(previous, settlement, 'european') : settlement - previous
}

const daysToCoupon: Calculation = (settlement, { previous, next }, basis) => {
  // With the US count both parts add up to the whole period.
  if (basis === 0) {
    return days360(previous, next, 'period') - days360(previous, settlement, 'us')
  }
  return basis === 4 ? days360(settlement, next, 'european') : next - settlement
}

const calculations: [name: string, calculate: Calculation][] = [
  [FUNCTION_NAMES_FINANCIAL.COUPPCD, (_settlement, { previous }) => previous],
  [FUNCTION_NAMES_FINANCIAL.COUPNCD, (_settlement, { next }) => next],
  [FUNCTION_NAMES_FINANCIAL.COUPNUM, (_settlement, { count }) => count],
  [
    FUNCTION_NAMES_FINANCIAL.COUPDAYS,
    (_settlement, { previous, next }, basis) => (basis === 1 ? next - previous : null),
  ],
  [FUNCTION_NAMES_FINANCIAL.COUPDAYBS, daysSinceCoupon],
  [FUNCTION_NAMES_FINANCIAL.COUPDAYSNC, daysToCoupon],
]

export function createCouponExecutors(): BaseFunction[] {
  const builtinOf = (
    functions: readonly (readonly unknown[])[],
    name: string,
  ): FunctionCtor | undefined =>
    functions.find(([, builtinName]) => builtinName === name)?.[0] as FunctionCtor | undefined
  const DaysBuiltin = builtinOf(functionDate, FUNCTION_NAMES_DATE.DAYS)
  if (!DaysBuiltin) return []
  const daysFunction = new DaysBuiltin(FUNCTION_NAMES_DATE.DAYS)
  // DAYS since serial 0 reads a date like the builtins do, date text included.
  const serialOf = (date: BaseValueObject): number =>
    Number(
      (
        daysFunction.calculate(scalar(date), NumberValueObject.create(0)) as BaseValueObject
      ).getValue(),
    )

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
        const from = serialOf(settlement)
        const coupons = couponsAround(
          from,
          serialOf(maturity),
          Math.floor(Number(scalar(frequency).getValue())),
        )
        const days = calculate(
          from,
          coupons,
          basis ? Math.floor(Number(scalar(basis).getValue())) : 0,
        )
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
