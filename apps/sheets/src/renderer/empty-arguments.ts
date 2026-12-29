/**
 * Empty arguments, as in Excel.
 *
 * =VLOOKUP(A1,T,2) takes the next smaller value if A1 isn't in T. =VLOOKUP(A1,T,2,)
 * doesn't, because Excel reads the empty argument as FALSE. It is the same in
 * HLOOKUP, MATCH and INDIRECT, and if the argument is an empty cell. Univer reads
 * it as if it wasn't there, so a lookup returns the value of another row.
 *
 * In ADDRESS, an empty argument is one that isn't there: Microsoft's example
 * =ADDRESS(1,1,,,"Sheet2") is Sheet2!$A$1. Univer gives #VALUE!.
 */
import {
  FUNCTION_NAMES_LOOKUP,
  functionLookup,
  IFunctionService,
  NumberValueObject,
  type ArrayValueObject,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import { matchesLastValue, takesLastMatch } from './last-match'
import type { UniverRuntime } from './univer-state'

type Result = ReturnType<BaseFunction['calculate']>
type Builtin = new (name: string) => BaseFunction

const builtin = (name: string): Builtin | undefined =>
  functionLookup.find(([, builtinName]) => builtinName === name)?.[0] as Builtin | undefined

function isEmpty(argument: BaseValueObject | undefined): boolean {
  if (argument === undefined) return false
  return (argument.isArray() ? (argument as ArrayValueObject).getFirstCell() : argument).isNull()
}

/// MATCH reads its last argument with the second method, and the others with the first.
const falseIfEmpty = (Original: Builtin): Builtin =>
  class extends Original {
    override getZeroOrOneByOneDefault(argument?: BaseValueObject): number | undefined {
      return isEmpty(argument) ? 0 : super.getZeroOrOneByOneDefault(argument)
    }

    override getMatchTypeValue(argument?: BaseValueObject): number | undefined {
      return isEmpty(argument) ? 0 : super.getMatchTypeValue(argument)
    }
  }

/// The third argument of ADDRESS says which parts get a $. Without it, both do.
const absoluteIfEmpty = (Original: Builtin): Builtin =>
  class extends Original {
    override calculate(...args: BaseValueObject[]): Result {
      if (args[2]?.isNull()) args[2] = NumberValueObject.create(1)
      return super.calculate(...args)
    }
  }

export function createEmptyArgumentFunctions(): BaseFunction[] {
  const { ADDRESS, HLOOKUP, INDIRECT, MATCH, VLOOKUP } = FUNCTION_NAMES_LOOKUP
  const fixes: [name: string, fix: (Original: Builtin) => Builtin][] = [
    [VLOOKUP, (Vlookup) => falseIfEmpty(takesLastMatch(Vlookup))],
    [HLOOKUP, (Hlookup) => falseIfEmpty(takesLastMatch(Hlookup))],
    [MATCH, (Match) => falseIfEmpty(matchesLastValue(Match))],
    [INDIRECT, falseIfEmpty],
    [ADDRESS, absoluteIfEmpty],
  ]
  return fixes.flatMap(([name, fix]) => {
    const Original = builtin(name)
    return Original ? [new (fix(Original))(name)] : []
  })
}

export function installEmptyArgumentFix(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const executors = createEmptyArgumentFunctions()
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
