/**
 * =IF(A1>0.50,"yes","no") is "yes" with 1 in A1.
 *
 * Univer takes a number in a formula for a text if it isn't written in its shortest
 * form, like 0.50, 2.0, .5 or 1e3. A number is never greater than a text, so the
 * formula above was always "no". Later versions of Univer take all of them for
 * numbers: https://github.com/dream-num/univer/pull/7794
 *
 * Here, the engine gets the shortest form when it reads a formula. The formula in the
 * cell stays as it was entered.
 */
import { ValueNodeFactory } from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

const NUMBER = String.raw`[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?`
const NUMBER_OR_ARRAY = new RegExp(`^\\s*(?:${NUMBER}\\s*$|\\{)`, 'i')
const TEXT_OR_NUMBER = new RegExp(`"[^"]*"|${NUMBER}`, 'gi')

/// 0.50 becomes 0.5, and {1.50,"1.50"} becomes {1.5,"1.50"}.
export function shortenNumbers(token: string): string {
  if (!NUMBER_OR_ARRAY.test(token)) return token
  return token.replace(TEXT_OR_NUMBER, (part) =>
    part.startsWith('"') ? part : String(Number(part)),
  )
}

export function installNumberLiterals(runtime: UniverRuntime): { dispose(): void } {
  const factory = runtime.univer.__getInjector().get(ValueNodeFactory)
  const create = factory.create.bind(factory)
  factory.create = (token) => create(shortenNumbers(token))
  return {
    dispose() {
      factory.create = create
    },
  }
}
