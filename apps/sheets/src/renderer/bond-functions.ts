/**
 * PRICE, YIELD, DURATION and MDURATION with the coupon dates of the coupon
 * functions.
 *
 * Univer steps back from one coupon to the next here too. A bond that matures on
 * 29 February then has a coupon on 29 August and not on the 31st, and one from
 * 28 February has none on the 29th of a leap year.
 *
 * For the last coupon period YIELD took the actual days until the maturity. With
 * actual/360 or actual/365 they don't fit the period, which has 90, 180 or 360
 * days or a part of 365. Excel takes what the days since the last coupon leave of
 * the period, like PRICE.
 *
 * The builtins keep the argument checks.
 */
import {
  FUNCTION_NAMES_FINANCIAL,
  IFunctionService,
  NumberValueObject,
  functionFinancial,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import { builtinOf, couponsAround, days360, serialOf } from './coupon-functions'
import type { UniverRuntime } from './univer-state'
import { scalar } from './yearfrac-function'

interface Bond {
  /// How many coupons are still to come, the one at the maturity included.
  count: number
  frequency: number
  /// The part of the current coupon period before the settlement.
  elapsed: number
  /// One coupon for a face value of 100.
  coupon: number
  redemption: number
}

function elapsedPart(settlement: number, maturity: number, frequency: number, basis: number) {
  const { previous, next, count } = couponsAround(settlement, maturity, frequency)
  let days = settlement - previous
  if (basis === 0) days = days360(previous, settlement, 'us')
  if (basis === 4) days = days360(previous, settlement, 'european')
  const periodDays = basis === 1 ? next - previous : (basis === 3 ? 365 : 360) / frequency
  return { count, elapsed: days / periodDays }
}

/// The value of all payments on the settlement date, and the sum of these values
/// times the coupon periods until each payment.
function presentValue(bond: Bond, growth: number): { value: number; weighted: number } {
  const { count, elapsed, coupon, redemption } = bond
  let value = 0
  let weighted = 0
  for (let number = 1; number <= count; number++) {
    const periods = number - elapsed
    const payment = number === count ? coupon + redemption : coupon
    const today = payment / growth ** periods
    value += today
    weighted += today * periods
  }
  return { value, weighted }
}

function priceOf(bond: Bond, yieldRate: number): number {
  const { count, frequency, elapsed, coupon, redemption } = bond
  // The last period has no compound interest.
  const value =
    count === 1
      ? (redemption + coupon) / (1 + ((1 - elapsed) * yieldRate) / frequency)
      : presentValue(bond, 1 + yieldRate / frequency).value
  return value - coupon * elapsed
}

function yieldOf(bond: Bond, price: number): number {
  const { count, frequency, elapsed, coupon, redemption } = bond
  const paid = price + coupon * elapsed
  if (count === 1) return (((redemption + coupon) / paid - 1) * frequency) / (1 - elapsed)
  // Newton's method with logarithms, because the logarithm of the value is almost
  // a straight line. It also finds a yield below 0.
  let growth = 1
  for (let step = 0; step < 50; step++) {
    const { value, weighted } = presentValue(bond, growth)
    const change = (value / paid) ** (value / weighted)
    growth *= change
    if (Math.abs(change - 1) < 1e-14) break
  }
  return (growth - 1) * frequency
}

function durationOf(bond: Bond, yieldRate: number): number {
  const { value, weighted } = presentValue(bond, 1 + yieldRate / bond.frequency)
  return weighted / value / bond.frequency
}

const calculations: [
  name: string,
  hasRedemption: boolean,
  calculate: (bond: Bond, given: number) => number,
][] = [
  [FUNCTION_NAMES_FINANCIAL.PRICE, true, priceOf],
  [FUNCTION_NAMES_FINANCIAL.YIELD, true, yieldOf],
  [FUNCTION_NAMES_FINANCIAL.DURATION, false, durationOf],
  [
    FUNCTION_NAMES_FINANCIAL.MDURATION,
    false,
    (bond, yieldRate) => durationOf(bond, yieldRate) / (1 + yieldRate / bond.frequency),
  ],
]

export function createBondExecutors(): BaseFunction[] {
  return calculations.flatMap(([name, hasRedemption, calculate]) => {
    const Builtin = builtinOf(functionFinancial, name)
    if (!Builtin) return []
    class BondFunction extends Builtin {
      override calculate(...args: BaseValueObject[]): BaseValueObject {
        const result = super.calculate(...args) as BaseValueObject
        if (result.isError()) return result
        const [settlement, maturity, ...rest] = args as [BaseValueObject, BaseValueObject]
        const numbers = (rest as BaseValueObject[]).map((value) => Number(scalar(value).getValue()))
        // The yield or the price is given.
        const [rate, given] = numbers as [number, number]
        const redemption = hasRedemption ? numbers[2]! : 100
        const [frequency, basis] = numbers.slice(hasRedemption ? 3 : 2).map(Math.floor) as [
          number,
          number?,
        ]
        const bond: Bond = {
          ...elapsedPart(serialOf(settlement), serialOf(maturity), frequency, basis ?? 0),
          frequency,
          coupon: (100 * rate) / frequency,
          redemption,
        }
        return NumberValueObject.create(calculate(bond, given))
      }
    }
    return [new BondFunction(name)]
  })
}

export function installBondFix(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const executors = createBondExecutors()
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
