/**
 * ODDFPRICE, ODDFYIELD, ODDLPRICE and ODDLYIELD, for a bond with a first or last coupon period of an
 * unusual length.
 *
 * Univer counts one or two coupon periods between the settlement and the first coupon, however many
 * there are. A bond with a first coupon eight years away was priced as if it came within the year.
 * The price at the last period was off because of the days that count.
 *
 * Here an odd period is split into normal ones, one after the other. The comments below say where
 * Excel counts the days in a way of its own.
 *
 * The builtins keep the argument checks.
 */
import {
  ErrorType,
  ErrorValueObject,
  FUNCTION_NAMES_FINANCIAL,
  IFunctionService,
  NumberValueObject,
  functionFinancial,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import {
  builtinOf,
  couponsAround,
  days360,
  isMonthEnd,
  monthsBefore,
  serialOf,
} from './coupon-functions'
import type { UniverRuntime } from './univer-state'
import { dateOf, scalar } from './yearfrac-function'

interface Bond {
  settlement: number
  maturity: number
  rate: number
  redemption: number
  frequency: number
  basis: number
}

function daysBetween(from: number, to: number, basis: number): number {
  if (basis === 0) return days360(from, to, 'us')
  return basis === 4 ? days360(from, to, 'european') : to - from
}

interface FirstPeriod {
  /// The coupon periods from the settlement until the first coupon.
  wait: number
  /// The first coupon as a multiple of a normal one.
  firstCoupon: number
  /// What has accrued on the settlement date, in coupons.
  accrued: number
  /// How many normal coupons follow the first one.
  following: number
}

function splitFirstPeriod(bond: Bond, issue: number, firstCoupon: number): FirstPeriod {
  const { settlement, maturity, frequency, basis } = bond
  const step = 12 / frequency
  const lengthOf = (start: number, end: number): number =>
    basis === 1 ? end - start : (basis === 3 ? 365 : 360) / frequency

  const { previous, next, count } = couponsAround(settlement, firstCoupon, frequency)
  const length = lengthOf(previous, next)
  // With 30 days a month the days until the next coupon are what the days since the last one leave.
  const days =
    basis === 0 || basis === 4
      ? length - daysBetween(previous, settlement, basis)
      : next - settlement
  let wait = count - 1 + days / length
  // Excel takes one period too many if the coupons are at the end of a month and the settlement is
  // earlier in a month without one.
  const inMonthOfCoupon = dateOf(next).getUTCMonth() === dateOf(settlement).getUTCMonth()
  if (isMonthEnd(dateOf(firstCoupon)) && !isMonthEnd(dateOf(settlement)) && !inMonthOfCoupon) wait++

  let coupon = 0
  let accrued = 0
  for (let end = firstCoupon; end > issue;) {
    const start = monthsBefore(end, step)
    const periodDays = lengthOf(start, end)
    coupon += start > issue ? 1 : daysBetween(issue, end, basis) / periodDays
    if (start < settlement) {
      const from = Math.max(start, issue)
      accrued += daysBetween(from, Math.min(end, settlement), basis) / periodDays
    }
    end = start
  }
  const following = couponsAround(firstCoupon, maturity, frequency).count
  return { wait, firstCoupon: coupon, accrued, following }
}

/// The value of all payments on the settlement date, and the sum of these values times the coupon
/// periods until each payment.
function presentValue(bond: Bond, period: FirstPeriod, growth: number) {
  const coupon = (100 * bond.rate) / bond.frequency
  let value = 0
  let weighted = 0
  for (let number = 0; number <= period.following; number++) {
    const periods = period.wait + number
    let payment = number === 0 ? coupon * period.firstCoupon : coupon
    if (number === period.following) payment += bond.redemption
    const today = payment / growth ** periods
    value += today
    weighted += today * periods
  }
  return { value, weighted }
}

function firstPeriodPrice(bond: Bond, period: FirstPeriod, yieldRate: number): number {
  const { value } = presentValue(bond, period, 1 + yieldRate / bond.frequency)
  return value - ((100 * bond.rate) / bond.frequency) * period.accrued
}

function firstPeriodYield(bond: Bond, period: FirstPeriod, price: number): number {
  const paid = price + ((100 * bond.rate) / bond.frequency) * period.accrued
  // Newton's method with logarithms, because the logarithm of the value is almost a straight line.
  let growth = 1
  for (let step = 0; step < 50; step++) {
    const { value, weighted } = presentValue(bond, period, growth)
    const change = (value / paid) ** (value / weighted)
    growth *= change
    if (Math.abs(change - 1) < 1e-14) break
  }
  return (growth - 1) * bond.frequency
}

interface LastPeriod {
  /// The last coupon as a multiple of a normal one.
  lastCoupon: number
  /// What has accrued on the settlement date, in coupons.
  accrued: number
  /// The coupon periods from the settlement until the maturity.
  remaining: number
}

function splitLastPeriod(bond: Bond, lastInterest: number): LastPeriod {
  const { settlement, maturity, frequency, basis } = bond
  const step = 12 / frequency
  // Excel counts the actual days for actual/360 and actual/365 too.
  const wholeDays = (from: number, to: number): number =>
    basis === 0 ? days360(from, to, 'period') : daysBetween(from, to, basis)

  const { count } = couponsAround(lastInterest, maturity, frequency)
  let lastCoupon = 0
  let accrued = 0
  let remaining = 0
  let start = lastInterest
  for (let number = 1; number <= count; number++) {
    const end = monthsBefore(start, -step)
    const periodDays = wholeDays(start, end)
    lastCoupon += number < count ? 1 : wholeDays(start, maturity) / periodDays
    if (end < settlement) accrued += 1
    else if (start < settlement) accrued += daysBetween(start, settlement, basis) / periodDays
    if (end > settlement) {
      const from = Math.max(start, settlement)
      remaining += daysBetween(from, Math.min(end, maturity), basis) / periodDays
    }
    start = end
  }
  return { lastCoupon, accrued, remaining }
}

/// The last period has no compound interest.
function lastPeriodPrice(bond: Bond, period: LastPeriod, yieldRate: number): number {
  const coupon = (100 * bond.rate) / bond.frequency
  const paid = bond.redemption + coupon * period.lastCoupon
  return paid / (1 + (period.remaining * yieldRate) / bond.frequency) - coupon * period.accrued
}

function lastPeriodYield(bond: Bond, period: LastPeriod, price: number): number {
  const coupon = (100 * bond.rate) / bond.frequency
  const paid = bond.redemption + coupon * period.lastCoupon
  return ((paid / (price + coupon * period.accrued) - 1) * bond.frequency) / period.remaining
}

const NAMES = FUNCTION_NAMES_FINANCIAL

const firstPeriodFunctions: [name: string, calculate: typeof firstPeriodPrice][] = [
  [NAMES.ODDFPRICE, firstPeriodPrice],
  [NAMES.ODDFYIELD, firstPeriodYield],
]

const lastPeriodFunctions: [name: string, calculate: typeof lastPeriodPrice][] = [
  [NAMES.ODDLPRICE, lastPeriodPrice],
  [NAMES.ODDLYIELD, lastPeriodYield],
]

/// `dates` is how many dates the function takes. The numbers after them are the same for all four.
function createExecutor(
  name: string,
  dates: number,
  calculate: (bond: Bond, dates: number[], given: number) => number,
): BaseFunction[] {
  const Builtin = builtinOf(functionFinancial, name)
  const Checks = builtinOf(functionFinancial, NAMES.ODDFPRICE)
  if (!Builtin || !Checks) return []
  class OddPeriodFunction extends Builtin {
    // The builtin ODDLYIELD wants one argument more than it takes.
    override minParams = dates + 4
    override maxParams = dates + 5

    override calculate(...args: BaseValueObject[]): BaseValueObject {
      let result = super.calculate(...args) as BaseValueObject
      const numberOf = (index: number): number =>
        args[index] ? Number(scalar(args[index]).getValue()) : 0
      const given = numberOf(dates + 1)
      // The search for the yield can fail with valid arguments. ODDFPRICE has the same checks.
      if (name === NAMES.ODDFYIELD && result.isError() && given > 0) {
        result = new Checks!(NAMES.ODDFPRICE).calculate(...args) as BaseValueObject
      }
      if (result.isError()) return result
      const serials = args.slice(0, dates).map(serialOf)
      const bond: Bond = {
        settlement: serials[0]!,
        maturity: serials[1]!,
        rate: numberOf(dates),
        redemption: numberOf(dates + 2),
        frequency: Math.floor(numberOf(dates + 3)),
        basis: Math.floor(numberOf(dates + 4)),
      }
      const value = calculate(bond, serials, given)
      return Number.isFinite(value)
        ? NumberValueObject.create(value)
        : ErrorValueObject.create(ErrorType.NUM)
    }
  }
  return [new OddPeriodFunction(name)]
}

export function createOddPeriodExecutors(): BaseFunction[] {
  return [
    ...firstPeriodFunctions.flatMap(([name, calculate]) =>
      createExecutor(name, 4, (bond, [, , issue, firstCoupon], given) =>
        calculate(bond, splitFirstPeriod(bond, issue!, firstCoupon!), given),
      ),
    ),
    ...lastPeriodFunctions.flatMap(([name, calculate]) =>
      createExecutor(name, 3, (bond, [, , lastInterest], given) =>
        calculate(bond, splitLastPeriod(bond, lastInterest!), given),
      ),
    ),
  ]
}

export function installOddPeriodFix(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const executors = createOddPeriodExecutors()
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
