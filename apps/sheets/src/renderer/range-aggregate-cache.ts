/**
 * Calculates SUM, AVERAGE, STDEV and the like once for a range.
 *
 * During a calculation, the engine reads the cells of a range only once, but each function went
 * through them again. For the share of a total in 9,000 rows (=B2/SUM($B$2:$B$9001)), these
 * were 81 million cells after every edit.
 */
import {
  FORMULA_REF_TO_ARRAY_CACHE,
  FUNCTION_NAMES_MATH,
  FUNCTION_NAMES_STATISTICAL,
  functionMath,
  functionStatistical,
  type ArrayValueObject,
  type BaseFunction,
} from '@univerjs/engine-formula'

type Calculate = BaseFunction['calculate']

/** With a range as the only argument, these have one value for it. */
const AGGREGATES: ReadonlySet<string> = new Set([
  FUNCTION_NAMES_MATH.SUM,
  FUNCTION_NAMES_MATH.SUMSQ,
  FUNCTION_NAMES_MATH.PRODUCT,
  FUNCTION_NAMES_STATISTICAL.AVERAGE,
  FUNCTION_NAMES_STATISTICAL.COUNT,
  FUNCTION_NAMES_STATISTICAL.COUNTA,
  FUNCTION_NAMES_STATISTICAL.MAX,
  FUNCTION_NAMES_STATISTICAL.MIN,
  FUNCTION_NAMES_STATISTICAL.MEDIAN,
  // STDEV, STDEVP, VAR and VARP are these, too.
  FUNCTION_NAMES_STATISTICAL.STDEV_S,
  FUNCTION_NAMES_STATISTICAL.STDEV_P,
  FUNCTION_NAMES_STATISTICAL.VAR_S,
  FUNCTION_NAMES_STATISTICAL.VAR_P,
])

export function installRangeAggregateCache(): { dispose(): void } {
  // Only for the arrays that the engine keeps, and drops at the end of each calculation.
  const resultsOf = new WeakMap<object, Map<Calculate, ReturnType<Calculate>>>()
  const { set } = FORMULA_REF_TO_ARRAY_CACHE
  FORMULA_REF_TO_ARRAY_CACHE.set = function (key: string, array: ArrayValueObject) {
    resultsOf.set(array, new Map())
    set.call(this, key, array)
  }

  const restore: (() => void)[] = []
  for (const [builtin, name] of [...functionMath, ...functionStatistical]) {
    if (!AGGREGATES.has(name as string)) continue
    const prototype = (builtin as { prototype: BaseFunction }).prototype
    const { calculate } = prototype
    prototype.calculate = function (...args) {
      const results = args.length === 1 && args[0] ? resultsOf.get(args[0]) : undefined
      if (!results) return calculate.apply(this, args)
      const result = results.get(calculate) ?? calculate.apply(this, args)
      results.set(calculate, result)
      return result
    }
    restore.push(() => {
      prototype.calculate = calculate
    })
  }

  return {
    dispose() {
      FORMULA_REF_TO_ARRAY_CACHE.set = set
      for (const undo of restore) undo()
    },
  }
}
