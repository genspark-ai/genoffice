/**
 * ACCRINT, the interest that a bond has earned since its issue.
 *
 * Excel adds up the coupon periods from the issue to the settlement. A whole one
 * counts as 1 and the others with their share of the days. Univer counts these
 * days with 30 for each month even if the basis is actual/actual. The farther
 * the first interest date is away, the more days are missing.
 *
 * It also reads the last argument as FALSE if it comes from a cell with TRUE.
 *
 * The builtin keeps the argument checks.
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

import { builtinOf, couponsAround, days360, serialOf, type Coupons } from './coupon-functions'
import type { UniverRuntime } from './univer-state'
import { scalar } from './yearfrac-function'

interface Bond {
  issue: number
  firstInterest: number
  settlement: number
  frequency: number
  basis: number
  /// FALSE leaves out the whole periods before the first interest date.
  sinceIssue: boolean
}

/// The coupon periods with accrued interest. Null if one starts before 1900.
export function accruedPeriods(bond: Bond): number | null {
  const { issue, firstInterest, settlement, frequency, basis, sinceIssue } = bond
  const days = (from: number, to: number): number => {
    if (basis === 0) return days360(from, to, 'us')
    return basis === 4 ? days360(from, to, 'european') : to - from
  }
  const share = (from: number, to: number, { previous, next }: Coupons): number =>
    days(from, to) / (basis === 1 ? next - previous : (basis === 3 ? 365 : 360) / frequency)
  /// The period that starts before the date and ends on it or after it.
  const periodAt = (date: number): Coupons => couponsAround(date - 1, firstInterest, frequency)

  const first = periodAt(firstInterest)
  let period = sinceIssue && settlement > firstInterest ? periodAt(settlement) : first
  // With actual/actual Excel takes the length of the first period for the last one.
  let periods = share(Math.max(period.previous, issue), settlement, first)
  while (period.previous > issue) {
    period = periodAt(period.previous)
    if (period.previous < issue) periods += share(issue, period.next, period)
    else if (sinceIssue) periods += 1
  }
  return period.previous < 0 ? null : periods
}

export function createAccrintExecutor(): BaseFunction | null {
  const Builtin = builtinOf(functionFinancial, FUNCTION_NAMES_FINANCIAL.ACCRINT)
  if (!Builtin) return null

  class AccrintFunction extends Builtin {
    override calculate(...args: BaseValueObject[]): BaseValueObject {
      const result = super.calculate(...args) as BaseValueObject
      if (result.isError()) return result
      const [issue, firstInterest, settlement, rate, par, frequency, basis, sinceIssue] = args as [
        BaseValueObject,
        BaseValueObject,
        BaseValueObject,
        BaseValueObject,
        BaseValueObject,
        BaseValueObject,
        BaseValueObject?,
        BaseValueObject?,
      ]
      const numberOf = (value: BaseValueObject): number => Number(scalar(value).getValue())
      const bond: Bond = {
        issue: serialOf(issue),
        firstInterest: serialOf(firstInterest),
        settlement: serialOf(settlement),
        frequency: Math.floor(numberOf(frequency)),
        basis: basis ? Math.floor(numberOf(basis)) : 0,
        sinceIssue: sinceIssue ? numberOf(sinceIssue) !== 0 : true,
      }
      const periods = accruedPeriods(bond)
      if (periods === null) return ErrorValueObject.create(ErrorType.NUM)
      return NumberValueObject.create(((numberOf(par) * numberOf(rate)) / bond.frequency) * periods)
    }
  }
  return new AccrintFunction(FUNCTION_NAMES_FINANCIAL.ACCRINT)
}

export function installAccrintFix(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const name = FUNCTION_NAMES_FINANCIAL.ACCRINT
  const original = functionService.getExecutor(name) ?? undefined
  const executor = createAccrintExecutor()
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
