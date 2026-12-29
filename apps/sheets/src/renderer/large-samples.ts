/**
 * Binomial, Poisson and hypergeometric probabilities for large samples.
 *
 * Univer multiplies factorials and powers. From 1,030 trials on, they don't fit into a
 * number anymore: =BINOM.DIST(600,12000,0.05,TRUE) and =POISSON.DIST(200,200,FALSE)
 * were an empty cell, and HYPGEOM.DIST was 0 for a population of 10,000. BINOM.INV
 * went through all trials without an answer. With 10,000 of them, that froze the
 * window for half a minute.
 *
 * The builtin functions keep the small samples. The probabilities here are from
 * C. Loader, Fast and Accurate Computation of Binomial Probabilities (2000).
 */
import {
  ArrayValueObject,
  ErrorType,
  ErrorValueObject,
  FUNCTION_NAMES_COMPATIBILITY as COMPATIBILITY,
  FUNCTION_NAMES_STATISTICAL as STATISTICAL,
  functionCompatibility,
  functionStatistical,
  IFunctionService,
  NumberValueObject,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

type FunctionCtor = new (name: string) => BaseFunction

/// How much more log(n!) is than Stirling's formula for it.
function stirlingError(n: number): number {
  if (n < 16) {
    let factorial = 1
    for (let i = 2; i <= n; i += 1) factorial *= i
    return Math.log(factorial) - (n + 0.5) * Math.log(n) + n - 0.5 * Math.log(2 * Math.PI)
  }
  const square = n * n
  return (1 / 12 - (1 / 360 - (1 / 1260 - 1 / (1680 * square)) / square) / square) / n
}

/// k * log(k / mean) + mean - k, also if k is close to the mean and little is left.
function deviance(k: number, mean: number): number {
  if (Math.abs(k - mean) > 0.1 * (k + mean)) return k * Math.log(k / mean) + mean - k
  const part = (k - mean) / (k + mean)
  let sum = (k - mean) * part
  let power = 2 * k * part
  for (let i = 3; ; i += 2) {
    power *= part * part
    const next = sum + power / i
    if (next === sum) return sum
    sum = next
  }
}

/// The probability of k hits in n trials. The chance of a miss is given as well,
/// because 1 - hit isn't exact for a small one.
function binomial(k: number, n: number, hit: number, miss: number): number {
  if (hit === 0 || miss === 0) return k === n * hit ? 1 : 0
  if (k === 0) return Math.exp(n * Math.log1p(-hit))
  if (k === n) return Math.exp(n * Math.log1p(-miss))
  const errors = stirlingError(n) - stirlingError(k) - stirlingError(n - k)
  const exponent = errors - deviance(k, n * hit) - deviance(n - k, n * miss)
  return Math.exp(exponent) * Math.sqrt(n / (2 * Math.PI * k * (n - k)))
}

interface Distribution {
  mean: number
  first: number
  last: number
  at(k: number): number
  /// at(k + 1) / at(k)
  growth(k: number): number
}

function binomialDistribution(n: number, hit: number, miss = 1 - hit): Distribution {
  return {
    mean: n * hit,
    first: 0,
    last: n,
    at: (k) => binomial(k, n, hit, miss),
    growth: (k) => (((n - k) / (k + 1)) * hit) / miss,
  }
}

function poissonDistribution(mean: number): Distribution {
  return {
    mean,
    first: 0,
    last: Infinity,
    at: (k) => {
      if (k === 0 || mean === 0) return k === 0 ? Math.exp(-mean) : 0
      return Math.exp(-stirlingError(k) - deviance(k, mean)) / Math.sqrt(2 * Math.PI * k)
    },
    growth: (k) => mean / (k + 1),
  }
}

/// A sample from a population of which some have the feature.
function hypergeometricDistribution(sample: number, some: number, all: number): Distribution {
  const share = sample / all
  const rest = (all - sample) / all
  return {
    mean: share * some,
    first: Math.max(0, sample + some - all),
    last: Math.min(sample, some),
    at: (k) =>
      (binomial(k, some, share, rest) * binomial(sample - k, all - some, share, rest)) /
      binomial(sample, all, share, rest),
    growth: (k) => (((some - k) / (k + 1)) * (sample - k)) / (all - some - sample + k + 1),
  }
}

/// Adds up probabilities, starting with the largest one, until they are too small to
/// change the sum.
function sumUp(distribution: Distribution, from: number, to: number): number {
  let sum = 0
  if (from > to) return sum
  let part = distribution.at(from)
  for (let k = from; k <= to && part > sum * 1e-17; k += 1) {
    sum += part
    part *= distribution.growth(k)
  }
  return sum
}

function sumDown(distribution: Distribution, from: number, to: number): number {
  let sum = 0
  if (from < to) return sum
  let part = distribution.at(from)
  for (let k = from; k >= to && part > sum * 1e-17; k -= 1) {
    sum += part
    part /= distribution.growth(k - 1)
  }
  return sum
}

/// The probability of low to high. If the mean is in between, it is what is left without
/// both ends.
function between(distribution: Distribution, low: number, high: number): number {
  const { mean, first, last } = distribution
  if (high < mean) return sumDown(distribution, high, Math.max(low, first))
  if (low > mean) return sumUp(distribution, low, Math.min(high, last))
  return 1 - sumDown(distribution, low - 1, first) - sumUp(distribution, high + 1, last)
}

/// The smallest number with a cumulative probability of at least alpha. With 1,001 fair
/// coins, 500 heads reach 0.5, which the sum can miss by a rounding error.
function smallestReaching(distribution: Distribution, alpha: number): number {
  const { first, last } = distribution
  let low = first
  let high = last
  while (low < high) {
    const middle = Math.floor((low + high) / 2)
    if (between(distribution, first, middle) >= alpha * (1 - 1e-12)) high = middle
    else low = middle + 1
  }
  return low
}

/// Excel has a limit for the number of trials.
const MOST_TRIALS = 2 ** 31 - 2

/// Takes the arguments of a function and gives its result, or nothing for #NUM!.
type Formula = (...args: number[]) => number | undefined

const binomDist: Formula = (k, n, hit, cumulative) => {
  if (k < 0 || k > n || n > MOST_TRIALS || hit < 0 || hit > 1) return undefined
  const trials = binomialDistribution(n, hit)
  return cumulative ? between(trials, 0, k) : trials.at(k)
}

const binomDistRange: Formula = (n, hit, low, high = low) => {
  if (low < 0 || high < low || high > n || n > MOST_TRIALS || hit < 0 || hit > 1) return undefined
  return between(binomialDistribution(n, hit), low, high)
}

const binomInv: Formula = (n, hit, alpha) => {
  if (n < 0 || n > MOST_TRIALS || hit <= 0 || hit >= 1 || alpha <= 0 || alpha >= 1) return undefined
  return smallestReaching(binomialDistribution(n, hit), alpha)
}

const poissonDist: Formula = (k, mean, cumulative) => {
  if (k < 0 || mean < 0) return undefined
  const events = poissonDistribution(mean)
  return cumulative ? between(events, 0, k) : events.at(k)
}

/// The misses before the last hit. The last trial is always a hit.
const negbinomDist: Formula = (misses, hits, hit, cumulative) => {
  if (misses < 0 || hits < 1 || hit <= 0 || hit >= 1) return undefined
  const n = misses + hits
  if (cumulative) return between(binomialDistribution(n, 1 - hit, hit), 0, misses)
  return (hits / n) * binomial(hits, n, hit, 1 - hit)
}

const hypgeomDist: Formula = (k, sample, some, all, cumulative) => {
  if (k < 0 || k > sample || k > some || k < sample + some - all) return undefined
  if (sample < 1 || sample > all || some < 1 || some > all) return undefined
  const draw = hypergeometricDistribution(sample, some, all)
  return cumulative ? between(draw, draw.first, k) : draw.at(k)
}

/// The names of each function, the arguments that are whole numbers, and its formula.
const functions: [names: string[], whole: number[], formula: Formula][] = [
  [[STATISTICAL.BINOM_DIST, COMPATIBILITY.BINOMDIST], [0, 1], binomDist],
  [[STATISTICAL.BINOM_DIST_RANGE], [0, 2, 3], binomDistRange],
  [[STATISTICAL.BINOM_INV, COMPATIBILITY.CRITBINOM], [0], binomInv],
  [[STATISTICAL.POISSON_DIST, COMPATIBILITY.POISSON], [0], poissonDist],
  [[STATISTICAL.NEGBINOM_DIST, COMPATIBILITY.NEGBINOMDIST], [0, 1], negbinomDist],
  [[STATISTICAL.HYPGEOM_DIST, COMPATIBILITY.HYPGEOMDIST], [0, 1, 2, 3], hypgeomDist],
]

/// The builtin functions can calculate everything up to here.
const LARGE = 100

function isLarge(argument: BaseValueObject): boolean {
  if (!argument.isArray()) return Number(argument.getValue()) > LARGE
  let large = false
  const array = argument as ArrayValueObject
  array.iterator((cell) => {
    large ||= Number(cell?.getValue()) > LARGE
    return !large
  })
  return large
}

/// The cell of an argument that belongs to a cell of the result. A single row or column
/// counts for all of them.
function cellAt(argument: BaseValueObject, row: number, column: number): BaseValueObject {
  if (!argument.isArray()) return argument
  const array = argument as ArrayValueObject
  const [rows, columns] = [array.getRowCount(), array.getColumnCount()]
  if ((rows > 1 && row >= rows) || (columns > 1 && column >= columns)) {
    return ErrorValueObject.create(ErrorType.NA)
  }
  const cell = array.get(rows === 1 ? 0 : row, columns === 1 ? 0 : column)
  return cell ?? NumberValueObject.create(0)
}

function calculateCell(cells: BaseValueObject[], whole: number[], formula: Formula) {
  const numbers = cells.map((cell) => (cell.isNull() ? cell : cell.convertToNumberObjectValue()))
  const error = cells.find((cell) => cell.isError()) ?? numbers.find((cell) => cell.isError())
  if (error) return error
  const args = numbers.map((number, i) => {
    const value = Number(number.getValue())
    return whole.includes(i) ? Math.floor(value) : value
  })
  const result = formula(...args)
  return result === undefined
    ? ErrorValueObject.create(ErrorType.NUM)
    : NumberValueObject.create(result)
}

const forLargeSamples = (Original: FunctionCtor, whole: number[], formula: Formula): FunctionCtor =>
  class extends Original {
    override calculate(...args: BaseValueObject[]): ReturnType<BaseFunction['calculate']> {
      if (!args.some(isLarge)) return super.calculate(...args)
      const arrays = args.filter((argument) => argument.isArray()) as ArrayValueObject[]
      const rowCount = Math.max(1, ...arrays.map((array) => array.getRowCount()))
      const columnCount = Math.max(1, ...arrays.map((array) => array.getColumnCount()))
      const calculateValueList = Array.from({ length: rowCount }, (_, row) =>
        Array.from({ length: columnCount }, (_, column) =>
          calculateCell(
            args.map((argument) => cellAt(argument, row, column)),
            whole,
            formula,
          ),
        ),
      )
      if (rowCount === 1 && columnCount === 1) return calculateValueList[0]![0]!
      return ArrayValueObject.create({
        calculateValueList,
        rowCount,
        columnCount,
        unitId: '',
        sheetId: '',
        row: -1,
        column: -1,
      })
    }
  }

export function createLargeSampleFunctions(): BaseFunction[] {
  const builtins = [...functionStatistical, ...functionCompatibility]
  return functions.flatMap(([names, whole, formula]) =>
    names.flatMap((name) => {
      const Original = builtins.find(([, builtinName]) => builtinName === name)?.[0] as
        FunctionCtor | undefined
      return Original ? [new (forLargeSamples(Original, whole, formula))(name)] : []
    }),
  )
}

export function installLargeSamples(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const executors = createLargeSampleFunctions()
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
