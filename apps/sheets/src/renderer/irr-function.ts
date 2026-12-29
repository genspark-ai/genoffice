/**
 * IRR and XIRR of an investment that loses money.
 *
 * Univer looks for the rate with Newton's method and takes whatever it ends up
 * with. The equation can have more solutions below -100%, and for a loss the
 * search often lands on one of them: 1,400 paid for 450 after one year and 450
 * after two is -25% a year, but came out as -142.9%. Nobody loses more than
 * everything, so such a result is dropped and the rate is searched for above
 * -100%, like RATE does.
 *
 * XIRR also turned down every negative guess with #NUM!. Excel takes one.
 *
 * The builtins keep the argument checks and all results that are possible.
 * Univer 1.7 has its own new search for both, 0.25 doesn't.
 */
import {
  ErrorType,
  ErrorValueObject,
  FUNCTION_NAMES_FINANCIAL,
  IFunctionService,
  NumberValueObject,
  functionFinancial,
  type ArrayValueObject,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import { SCAN_POINTS, bisect } from './rate-function'
import type { UniverRuntime } from './univer-state'

type FunctionCtor = new (name: string) => BaseFunction

const DEFAULT_GUESS = 0.1

/// The rate above -100% that makes the present value zero. If there are several,
/// it is the one closest to the guess.
export function solveReturn(presentValue: (rate: number) => number, guess: number): number | null {
  if (!(guess > -1)) return null
  let closest: number | null = null
  let previous: { rate: number; value: number } | null = null
  for (const rate of SCAN_POINTS) {
    const value = presentValue(rate)
    if (!Number.isFinite(value)) {
      previous = null
      continue
    }
    if (previous && Math.sign(value) !== Math.sign(previous.value)) {
      const root = bisect(presentValue, previous.rate, rate, previous.value)
      if (closest === null || Math.abs(root - guess) < Math.abs(closest - guess)) closest = root
    }
    previous = { rate, value }
  }
  return closest
}

/// No rate at all, or one that says more than everything was lost.
function isMissing(result: BaseValueObject): boolean {
  return result.isError() ? result.getValue() === ErrorType.NUM : Number(result.getValue()) <= -1
}

function builtinOf(name: string): FunctionCtor | undefined {
  return functionFinancial.find(([, builtinName]) => builtinName === name)?.[0] as
    FunctionCtor | undefined
}

interface IrrMethods {
  _handleSingleObject(
    values: BaseValueObject,
    guess: BaseValueObject,
    row?: number,
    column?: number,
  ): BaseValueObject
  _getValues(values: BaseValueObject): { _values: number[] }
}

export function createIrrExecutor(): BaseFunction | null {
  const IrrBuiltin = builtinOf(FUNCTION_NAMES_FINANCIAL.IRR)
  const { _handleSingleObject: solve, _getValues: read } = (IrrBuiltin?.prototype ??
    {}) as Partial<IrrMethods>
  if (!IrrBuiltin || !solve || !read) return null

  class IrrAboveTotalLoss extends IrrBuiltin {
    _handleSingleObject(
      values: BaseValueObject,
      guess: BaseValueObject,
      row = 0,
      column = 0,
    ): BaseValueObject {
      const result = solve!.call(this, values, guess, row, column)
      if (!isMissing(result) || !values.isArray()) return result
      const { _values: amounts } = read!.call(this, values)
      const rate = solveReturn(
        (r) => amounts.reduce((sum, amount, at) => sum + amount / (1 + r) ** (at + 1), 0),
        Number(guess.getValue()),
      )
      if (rate === null) return ErrorValueObject.create(ErrorType.NUM)
      return NumberValueObject.create(rate, row === 0 && column === 0 ? '0%' : undefined)
    }
  }
  return new IrrAboveTotalLoss(FUNCTION_NAMES_FINANCIAL.IRR)
}

interface XirrMethods {
  _checkErrors(
    values: BaseValueObject,
    dates: BaseValueObject,
  ): { _values?: number[]; _dates?: number[] }
}

/// The guess of XIRR the way the builtin reads it. An error in it gives NaN.
function guessOf(guess: BaseValueObject | undefined): number {
  if (!guess || guess.isNull()) return DEFAULT_GUESS
  const cell = guess.isArray() ? (guess as ArrayValueObject).getFirstCell() : guess
  return Number(cell.getValue())
}

export function createXirrExecutor(): BaseFunction | null {
  const XirrBuiltin = builtinOf(FUNCTION_NAMES_FINANCIAL.XIRR)
  const { _checkErrors: read } = (XirrBuiltin?.prototype ?? {}) as Partial<XirrMethods>
  if (!XirrBuiltin || !read) return null

  class XirrAboveTotalLoss extends XirrBuiltin {
    override calculate(
      values: BaseValueObject,
      dates: BaseValueObject,
      guess?: BaseValueObject,
    ): BaseValueObject {
      const args = guess ? [values, dates, guess] : [values, dates]
      const result = super.calculate(...args) as BaseValueObject
      if (!isMissing(result)) return result
      const { _values: amounts, _dates: days } = read!.call(this, values, dates)
      if (!amounts || !days || amounts.length !== days.length) return result
      const years = days.map((day) => (day - days[0]!) / 365)
      const rate = solveReturn(
        (r) => amounts.reduce((sum, amount, at) => sum + amount / (1 + r) ** years[at]!, 0),
        guessOf(guess),
      )
      return rate === null ? ErrorValueObject.create(ErrorType.NUM) : NumberValueObject.create(rate)
    }
  }
  return new XirrAboveTotalLoss(FUNCTION_NAMES_FINANCIAL.XIRR)
}

export function installIrrFix(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const executors = [createIrrExecutor(), createXirrExecutor()].filter(
    (executor): executor is BaseFunction => executor !== null,
  )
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
